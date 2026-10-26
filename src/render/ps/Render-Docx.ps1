param(
    [Parameter(Mandatory = $true)]
    [string]$InputPath,
    [Parameter(Mandatory = $true)]
    [string]$OutDir,
    [Parameter(Mandatory = $true)]
    [int]$Dpi,
    [Parameter(Mandatory = $false)]
    [switch]$PdfOnly
)

[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)
 $ErrorActionPreference = 'Stop'
$word = $null
$documents = $null
$document = $null
$pdfDocument = $null
$wordPid = 0
$wordStartTicks = 0L
$success = $false
$failureMessage = $null
$pidFile = Join-Path $PSScriptRoot ("word-{0}.pid" -f $PID)

function Get-WinwordProcessIds {
    return @(Get-Process -Name WINWORD -ErrorAction SilentlyContinue | ForEach-Object { [int]$_.Id })
}

function Stop-OwnedWordProcess {
    if ($wordPid -le 0 -or $wordStartTicks -le 0) {
        return
    }

    $process = Get-Process -Id $wordPid -ErrorAction SilentlyContinue
    if ($null -ne $process -and $process.ProcessName -eq 'WINWORD' -and $process.StartTime.ToUniversalTime().Ticks -eq $wordStartTicks) {
        Stop-Process -Id $wordPid -Force -ErrorAction SilentlyContinue
    }
}

function Release-ComObject {
    param([object]$ComObject)
    if ($null -ne $ComObject -and [Runtime.InteropServices.Marshal]::IsComObject($ComObject)) {
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($ComObject)
    }
}

function Wait-WinRtOperation {
    param([object]$Operation, [Type]$ResultType)

    $method = [System.WindowsRuntimeSystemExtensions].GetMethods() |
        Where-Object { $_.Name -eq 'AsTask' -and $_.IsGenericMethodDefinition -and $_.GetParameters().Count -eq 1 } |
        Select-Object -First 1
    if ($null -eq $method) {
        throw 'Could not locate the WinRT IAsyncOperation AsTask helper.'
    }

    $task = $method.MakeGenericMethod($ResultType).Invoke($null, @($Operation))
    $task.Wait()
    return $task.Result
}

function Wait-WinRtAction {
    param([object]$Action)

    $method = [System.WindowsRuntimeSystemExtensions].GetMethods() |
        Where-Object { $_.Name -eq 'AsTask' -and -not $_.IsGenericMethod -and $_.GetParameters().Count -eq 1 } |
        Select-Object -First 1
    if ($null -eq $method) {
        throw 'Could not locate the WinRT IAsyncAction AsTask helper.'
    }

    $task = $method.Invoke($null, @($Action))
    $task.Wait()
}

try {
    if ($Dpi -lt 1) {
        throw 'Dpi must be a positive integer.'
    }
    if (-not (Test-Path -LiteralPath $InputPath -PathType Leaf)) {
        throw "Input file does not exist: $InputPath"
    }

    $OutDir = [IO.Path]::GetFullPath($OutDir)
    New-Item -ItemType Directory -Path $OutDir -Force | Out-Null
    $InputPath = [IO.Path]::GetFullPath($InputPath)
    [string]$copyPath = Join-Path $OutDir ([IO.Path]::GetFileName($InputPath))
    $baseName = [IO.Path]::GetFileNameWithoutExtension($copyPath)
    # Keep provider metadata out of Word COM's string argument binding.
    [string]$pdfPath = Join-Path $OutDir ($baseName + '.pdf')
    Copy-Item -LiteralPath $InputPath -Destination $copyPath -Force

    Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class DocxRenderWindow {
    [DllImport("user32.dll")]
    public static extern uint GetWindowThreadProcessId(IntPtr window, out uint processId);
}
'@ | Out-Null

    $beforePids = Get-WinwordProcessIds
    $word = New-Object -ComObject Word.Application
    $documents = $word.Documents
    $launchDeadline = [DateTime]::UtcNow.AddSeconds(20)
    while ([DateTime]::UtcNow -lt $launchDeadline -and $wordPid -eq 0) {
        $afterPids = Get-WinwordProcessIds
        $newPids = @($afterPids | Where-Object { $beforePids -notcontains $_ })
        if ($newPids.Count -gt 0) {
            $windowPid = [uint32]0
            if ($word.Hwnd -gt 0) {
                [void][DocxRenderWindow]::GetWindowThreadProcessId([IntPtr]$word.Hwnd, [ref]$windowPid)
            }

            if ($newPids -contains [int]$windowPid) {
                $wordPid = [int]$windowPid
            }
            elseif ($newPids.Count -eq 1) {
                $wordPid = [int]$newPids[0]
            }
        }

        if ($wordPid -eq 0) {
            Start-Sleep -Milliseconds 100
        }
    }

    if ($wordPid -le 0) {
        throw 'Could not identify the new WINWORD process created for this render; no existing Word process was changed.'
    }

    $wordProcess = Get-Process -Id $wordPid -ErrorAction Stop
    $wordStartTicks = $wordProcess.StartTime.ToUniversalTime().Ticks
    [IO.File]::WriteAllText($pidFile, ('{0} {1}' -f $wordPid, $wordStartTicks))

    $word.Visible = $false
    $word.DisplayAlerts = 0
    $word.AutomationSecurity = 3
    $document = $documents.OpenNoRepairDialog($copyPath, $false, $true, $false)
    $wordPageCount = [int]$document.ComputeStatistics(2)
    $document.ExportAsFixedFormat($pdfPath, 17, $false, 0, 0, 1, $wordPageCount, 0, $true, $true, 0, $true, $true, $false)
    $document.Close(0)
    [object]$quitSaveChanges = 0
    [object]$quitOriginalFormat = 0
    [object]$quitRouteDocument = 0
    $word.Quit([ref]$quitSaveChanges, [ref]$quitOriginalFormat, [ref]$quitRouteDocument)

    $pageCount = 0
    $pngPaths = New-Object 'System.Collections.Generic.List[string]'

    if (-not $PdfOnly) {
        Add-Type -AssemblyName System.Runtime.WindowsRuntime
        [Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime] | Out-Null
        [Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType = WindowsRuntime] | Out-Null
        [Windows.Storage.Streams.DataReader, Windows.Storage, ContentType = WindowsRuntime] | Out-Null
        [Windows.Data.Pdf.PdfPageRenderOptions, Windows.Data.Pdf, ContentType = WindowsRuntime] | Out-Null

        $pdfFile = Wait-WinRtOperation ([Windows.Storage.StorageFile]::GetFileFromPathAsync($pdfPath)) ([Windows.Storage.StorageFile])
        $pdfDocument = Wait-WinRtOperation ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($pdfFile)) ([Windows.Data.Pdf.PdfDocument])
        $pageCount = [int]$pdfDocument.PageCount

    for ($pageIndex = 0; $pageIndex -lt $pageCount; $pageIndex++) {
        $page = $pdfDocument.GetPage([uint32]$pageIndex)
        $stream = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
        $options = New-Object Windows.Data.Pdf.PdfPageRenderOptions
        $options.DestinationWidth = [uint32][Math]::Ceiling($page.Size.Width * $Dpi / 96.0)
        $options.DestinationHeight = [uint32][Math]::Ceiling($page.Size.Height * $Dpi / 96.0)
        Wait-WinRtAction ($page.RenderToStreamAsync($stream, $options))
        [void]$stream.Seek(0)
        $reader = New-Object Windows.Storage.Streams.DataReader($stream.GetInputStreamAt(0))
        $byteCount = [uint32]$stream.Size
        Wait-WinRtOperation ($reader.LoadAsync($byteCount)) ([uint32]) | Out-Null
        $imageBytes = New-Object byte[] ([int]$byteCount)
        $reader.ReadBytes($imageBytes)

        $pngPath = Join-Path $OutDir ('{0}-page-{1:D4}.png' -f $baseName, ($pageIndex + 1))
        [IO.File]::WriteAllBytes($pngPath, $imageBytes)
        $pngPaths.Add($pngPath)

        $reader.Dispose()
        $stream.Dispose()
        $page.Dispose()
    }
    }

    $manifest = [ordered]@{
        pdf = $pdfPath
        pageCount = $pageCount
        pages = @($pngPaths.ToArray())
        wordPageCount = $wordPageCount
    }
    $success = $true
}
catch {
    $failureMessage = $_.Exception.Message
}
finally {
    if (-not $success) {
        Stop-OwnedWordProcess
    }

    if ($null -ne $pdfDocument) {
        Release-ComObject $pdfDocument
    }
    Release-ComObject $document
    Release-ComObject $documents
    Release-ComObject $word
    if (Test-Path -LiteralPath $pidFile) {
        Remove-Item -LiteralPath $pidFile -Force -ErrorAction SilentlyContinue
    }
}

if (-not $success) {
    [Console]::Error.WriteLine($failureMessage)
    exit 1
}

$manifest | ConvertTo-Json -Depth 4 -Compress
