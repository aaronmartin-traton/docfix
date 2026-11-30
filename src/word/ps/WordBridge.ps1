param(
    [Parameter(Mandatory = $true)]
    [ValidateSet('status', 'snapshot', 'publish', 'apply', 'fields', 'save')]
    [string]$Command,

    [Parameter(Mandatory = $true)]
    [string]$ParamsFile,

    [Parameter(Mandatory = $false)]
    [string]$PidFile = ''
)

[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)
$ErrorActionPreference = 'Stop'

$script:stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
$script:app = $null
$script:ownedWord = $false
$script:wordProcessId = 0
$script:wordStartTicks = [long]0
$script:openedDocument = $null
$script:documentWasOpen = $false
$script:displayAlertsBefore = $null
$script:automationSecurityBefore = $null
$script:alertsCaptured = $false
$script:automationCaptured = $false
$script:errorCode = $null
$script:lastComHresult = $null
$script:partialApply = $null
$script:failed = $false
$script:rpcRejections = 0
$script:cleanupFailures = [System.Collections.Generic.List[string]]::new()
$script:pidFilePath = ''
$script:pidFileWritten = $false
$script:preexistingWordPids = @()

if (-not [string]::IsNullOrWhiteSpace($PidFile)) {
    try {
        $stalePidPath = [IO.Path]::GetFullPath($PidFile)
        if ([IO.File]::Exists($stalePidPath)) {
            [IO.File]::Delete($stalePidPath)
        }
    }
    catch { }
}

function Get-WinwordProcessIds {
    return @(Get-Process -Name WINWORD -ErrorAction SilentlyContinue | ForEach-Object { [int]$_.Id })
}

function Get-ComHResult {
    param($ErrorRecord)
    $exception = $ErrorRecord.Exception
    while ($null -ne $exception) {
        if ($exception -is [System.Runtime.InteropServices.COMException]) {
            return [long]($exception.HResult -band 0xFFFFFFFFL)
        }
        $exception = $exception.InnerException
    }
    return $null
}

function Format-HResult {
    param([long]$HResult)
    return ('0x{0:X8}' -f $HResult)
}

function Throw-WordError {
    param(
        [string]$Message,
        [string]$Code = $null
    )
    $script:errorCode = $Code
    throw $Message
}

function Add-CleanupFailure {
    param([string]$Message)
    [void]$script:cleanupFailures.Add($Message)
}

# Retries Word calls rejected with RPC_E_CALL_REJECTED (0x80010001) only.
function Invoke-WordCall {
    param(
        [string]$Name,
        [scriptblock]$Action
    )
    for ($attempt = 1; $attempt -le 6; $attempt++) {
        try {
            $result = & $Action
            return ,$result
        }
        catch {
            $hresult = Get-ComHResult $_
            if ($hresult -eq [long]2147559185 -and $attempt -lt 6) {
                $script:rpcRejections++
                Start-Sleep -Milliseconds (100 * $attempt)
                continue
            }
            if ($null -ne $hresult) {
                $script:lastComHresult = $hresult
            }
            throw ('{0} failed: {1}' -f $Name, $_.Exception.Message)
        }
    }
    throw ('{0} failed: COM retry limit reached.' -f $Name)
}

function Resolve-RequiredFile {
    param(
        [string]$Path,
        [string]$Label
    )
    if ([string]::IsNullOrWhiteSpace($Path)) {
        Throw-WordError ("'{0}' is required." -f $Label)
    }
    $fullPath = [IO.Path]::GetFullPath($Path)
    if (-not [IO.File]::Exists($fullPath)) {
        Throw-WordError ("File does not exist: {0}" -f $fullPath)
    }
    return $fullPath
}

function Test-SamePath {
    param(
        [string]$Left,
        [string]$Right
    )
    if ([string]::IsNullOrEmpty($Left) -or [string]::IsNullOrEmpty($Right)) {
        return $false
    }
    $leftFull = $Left
    $rightFull = $Right
    try { $leftFull = [IO.Path]::GetFullPath($Left) } catch { $leftFull = $Left }
    try { $rightFull = [IO.Path]::GetFullPath($Right) } catch { $rightFull = $Right }
    return [string]::Equals($leftFull.TrimEnd([char]92), $rightFull.TrimEnd([char]92), [StringComparison]::OrdinalIgnoreCase)
}

function Get-PropertyOrNull {
    param(
        $Object,
        [string]$Name
    )
    if ($null -eq $Object) {
        return $null
    }
    $property = $Object.PSObject.Properties[$Name]
    if ($null -eq $property) {
        return $null
    }
    return ,$property.Value
}

function Get-WordProcessIdForApplication {
    param($Application)
    $processes = @(Get-Process -Name WINWORD -ErrorAction SilentlyContinue)
    if ($processes.Count -eq 0) {
        return 0
    }
    # One WINWORD process is the common case and needs no window lookup (Application.Hwnd and the
    # P/Invoke compile together cost seconds on every command).
    if ($processes.Count -eq 1) {
        return [int]$processes[0].Id
    }
    $candidate = 0
    try {
        $handle = [long]$Application.Hwnd
        if ($handle -ne 0) {
            if (-not ('DocxWordWindow' -as [type])) {
                Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class DocxWordWindow {
    [DllImport("user32.dll")]
    public static extern uint GetWindowThreadProcessId(IntPtr window, out uint processId);
}
'@ | Out-Null
            }
            $windowProcessId = [uint32]0
            [void][DocxWordWindow]::GetWindowThreadProcessId([IntPtr]$handle, [ref]$windowProcessId)
            $candidate = [int]$windowProcessId
        }
    }
    catch {
        $candidate = 0
    }
    if ($candidate -gt 0 -and @($processes | Where-Object { $_.Id -eq $candidate }).Count -gt 0) {
        return $candidate
    }
    return 0
}

function Initialize-WordState {
    if ($null -eq $script:app) {
        return
    }
    try {
        $script:displayAlertsBefore = [int]$script:app.DisplayAlerts
        $script:app.DisplayAlerts = 0
        $script:alertsCaptured = $true
    }
    catch {
        $script:alertsCaptured = $false
    }
    try {
        $script:automationSecurityBefore = [int]$script:app.AutomationSecurity
        $script:app.AutomationSecurity = 3
        $script:automationCaptured = $true
    }
    catch {
        $script:automationCaptured = $false
    }
}

function Initialize-WordApplication {
    $existing = $null
    try {
        $existing = [Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application')
    }
    catch {
        $existing = $null
    }

    if ($null -ne $existing) {
        $script:app = $existing
        $script:ownedWord = $false
        $script:wordProcessId = Get-WordProcessIdForApplication $script:app
        Initialize-WordState
        return
    }

    $before = @(Get-WinwordProcessIds)
    $script:preexistingWordPids = $before
    try {
        $script:app = New-Object -ComObject Word.Application
    }
    catch {
        $script:app = $null
        Throw-WordError ("Could not start Word: {0}" -f $_.Exception.Message) 'WORD_UNAVAILABLE'
    }
    $script:ownedWord = $true

    $detected = Get-WordProcessIdForApplication $script:app
    if ($detected -gt 0 -and $before -contains $detected) {
        # New-Object returned the already-running instance; it is not ours.
        $script:ownedWord = $false
        $script:wordProcessId = $detected
        Initialize-WordState
        return
    }
    if ($detected -gt 0) {
        $script:wordProcessId = $detected
    }

    $deadline = [DateTime]::UtcNow.AddSeconds(20)
    while ([DateTime]::UtcNow -lt $deadline -and $script:wordProcessId -eq 0) {
        $newIds = @(Get-WinwordProcessIds | Where-Object { $before -notcontains $_ })
        if ($newIds.Count -eq 1) {
            $script:wordProcessId = [int]$newIds[0]
        }
        if ($script:wordProcessId -eq 0) {
            Start-Sleep -Milliseconds 100
        }
    }

    if ($script:wordProcessId -eq 0) {
        Throw-WordError 'Could not identify the WINWORD process created for this command.' 'WORD_UNAVAILABLE'
    }

    $process = Get-Process -Id $script:wordProcessId -ErrorAction Stop
    if ($process.ProcessName -ne 'WINWORD') {
        Throw-WordError ("Process {0} is not WINWORD." -f $script:wordProcessId) 'WORD_UNAVAILABLE'
    }
    $script:wordStartTicks = $process.StartTime.ToUniversalTime().Ticks
    if (-not [string]::IsNullOrWhiteSpace($PidFile)) {
        try {
            $pidPath = [IO.Path]::GetFullPath($PidFile)
            $pidDirectory = [IO.Path]::GetDirectoryName($pidPath)
            if (-not [string]::IsNullOrEmpty($pidDirectory) -and -not [IO.Directory]::Exists($pidDirectory)) {
                [void][IO.Directory]::CreateDirectory($pidDirectory)
            }
            [IO.File]::WriteAllText($pidPath, ('{0} {1}' -f $script:wordProcessId, $script:wordStartTicks))
            $script:pidFilePath = $pidPath
            $script:pidFileWritten = $true
        }
        catch {
            Add-CleanupFailure ("Could not write the PID file: {0}" -f $_.Exception.Message)
        }
    }
    try { $script:app.Visible = $false } catch { }
    Initialize-WordState
}

function Find-OpenWordDocument {
    param(
        $Application,
        [string]$FullPath
    )
    $documentCount = [int](Invoke-WordCall 'documents count' { [int]$Application.Documents.Count })
    for ($documentIndex = 1; $documentIndex -le $documentCount; $documentIndex++) {
        $candidate = Invoke-WordCall 'documents item' { $Application.Documents.Item($documentIndex) }
        $candidatePath = $null
        try { $candidatePath = [string]$candidate.FullName } catch { $candidatePath = $null }
        if (Test-SamePath $candidatePath $FullPath) {
            return ,$candidate
        }
    }
    return $null
}

function Get-WordDocument {
    param(
        $Application,
        [string]$FullPath
    )
    $existing = Find-OpenWordDocument $Application $FullPath
    if ($null -ne $existing) {
        $script:documentWasOpen = $true
        return ,$existing
    }
    $script:documentWasOpen = $false
    $document = Invoke-WordCall 'documents open' { $Application.Documents.Open($FullPath, $false, $false, $false) }
    $script:openedDocument = $document
    return ,$document
}

function Close-OpenedDocument {
    param([bool]$Force = $false)
    if ($null -eq $script:openedDocument) {
        return
    }
    $document = $script:openedDocument
    $script:openedDocument = $null
    try {
        Invoke-WordCall 'document close' { $document.Close(0); $true } | Out-Null
    }
    catch {
        Add-CleanupFailure ("Could not close the document opened by this command: {0}" -f $_.Exception.Message)
    }
    try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($document) } catch { }
}

function Restore-WordState {
    if ($null -eq $script:app) {
        return
    }
    if ($script:alertsCaptured) {
        try {
            Invoke-WordCall 'display alerts restore' { $script:app.DisplayAlerts = $script:displayAlertsBefore; $true } | Out-Null
        }
        catch {
            Add-CleanupFailure ("Could not restore DisplayAlerts: {0}" -f $_.Exception.Message)
        }
    }
    if ($script:automationCaptured) {
        try {
            Invoke-WordCall 'automation security restore' { $script:app.AutomationSecurity = $script:automationSecurityBefore; $true } | Out-Null
        }
        catch {
            Add-CleanupFailure ("Could not restore AutomationSecurity: {0}" -f $_.Exception.Message)
        }
    }
}

function Get-OwnedWordProcess {
    if ($script:wordProcessId -le 0) {
        return $null
    }
    $process = Get-Process -Id $script:wordProcessId -ErrorAction SilentlyContinue
    if ($null -eq $process -or $process.ProcessName -ne 'WINWORD') {
        return $null
    }
    # A reused PID belongs to someone else; only the process recorded at start is owned.
    if ($script:wordStartTicks -ne 0 -and $process.StartTime.ToUniversalTime().Ticks -ne $script:wordStartTicks) {
        return $null
    }
    return $process
}

function Close-WordApplication {
    if ($null -eq $script:app) {
        return
    }
    if ($script:ownedWord) {
        try {
            $saveChanges = [object]0
            $originalFormat = [object]0
            $routeDocument = [object]0
            Invoke-WordCall 'application quit' { $script:app.Quit([ref]$saveChanges, [ref]$originalFormat, [ref]$routeDocument); $true } | Out-Null
        }
        catch {
            Add-CleanupFailure ("Could not quit Word: {0}" -f $_.Exception.Message)
        }
        for ($wait = 0; $wait -lt 50; $wait++) {
            if ($null -eq (Get-OwnedWordProcess)) {
                break
            }
            Start-Sleep -Milliseconds 100
        }
        # Only the automation process recorded for this invocation is stopped. Other WINWORD
        # processes, including ones the user starts while this command runs, are never touched.
        $owned = Get-OwnedWordProcess
        if ($null -ne $owned) {
            Stop-Process -Id $owned.Id -Force -ErrorAction SilentlyContinue
            Start-Sleep -Milliseconds 200
            if ($null -ne (Get-OwnedWordProcess)) {
                Add-CleanupFailure ("Could not stop WINWORD process {0} started by this command." -f $owned.Id)
            }
        }
    }
    try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($script:app) } catch { }
    $script:app = $null
}

function Replace-FileSafely {
    param(
        [string]$TargetPath,
        [string]$SourcePath,
        [string]$ExpectedHash
    )
    if ($ExpectedHash -and $ExpectedHash -notmatch '^[a-fA-F0-9]{64}$') {
        Throw-WordError 'Invalid expected document hash.'
    }
    if (-not ('DocxPublishFiles' -as [type])) {
        Add-Type -Path (Join-Path $PSScriptRoot 'PublishFiles.cs') | Out-Null
    }
    for ($attempt = 1; $attempt -le 5; $attempt++) {
        $files = $null
        try {
            $files = [DocxPublishFiles]::new($TargetPath, $SourcePath, $ExpectedHash)
            $files.Commit()
            return
        }
        catch {
            $failure = $_.Exception.GetBaseException()
            if ($failure -is [DocxPublishConflictException]) {
                Throw-WordError $failure.Message 'WORD_DOC_DIRTY'
            }
            if ($attempt -lt 5 -and $failure -is [IO.IOException]) {
                Start-Sleep -Milliseconds (100 * $attempt)
                continue
            }
            throw
        }
        finally {
            if ($null -ne $files) { $files.Dispose() }
        }
    }
}

function ConvertTo-FlatOpcPackage {
    param(
        [string]$FlatOpc,
        [string]$OutPath
    )
    $packageNamespace = 'http://schemas.microsoft.com/office/2006/xmlPackage'
    $relationshipsNamespace = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    $utf8 = [System.Text.UTF8Encoding]::new($false)

    $flatDocument = New-Object System.Xml.XmlDocument
    $flatDocument.PreserveWhitespace = $true
    try {
        $flatDocument.LoadXml($FlatOpc)
    }
    catch {
        Throw-WordError ("WordOpenXML is not valid XML: {0}" -f $_.Exception.Message)
    }
    $namespaces = [System.Xml.XmlNamespaceManager]::new($flatDocument.NameTable)
    $namespaces.AddNamespace('pkg', $packageNamespace)

    $entries = [System.Collections.Generic.List[object]]::new()
    $partNames = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $xmlDocuments = [System.Collections.Generic.Dictionary[string, object]]::new([StringComparer]::OrdinalIgnoreCase)
    $xmlParts = 0
    $binaryParts = 0

    foreach ($part in $flatDocument.SelectNodes('//pkg:part', $namespaces)) {
        $name = $part.GetAttribute('name', $packageNamespace)
        $contentType = $part.GetAttribute('contentType', $packageNamespace)
        if ([string]::IsNullOrEmpty($name)) {
            Throw-WordError 'A WordOpenXML part has no pkg:name.'
        }
        if ([string]::IsNullOrEmpty($contentType)) {
            Throw-WordError ("WordOpenXML part {0} has no pkg:contentType." -f $name)
        }
        $partName = $name.TrimStart('/')
        if ($partNames.Contains($partName)) {
            Throw-WordError ("WordOpenXML contains duplicate part {0}." -f $partName)
        }

        $binaryData = $part.SelectSingleNode('./pkg:binaryData', $namespaces)
        if ($null -ne $binaryData) {
            try {
                $bytes = [Convert]::FromBase64String($binaryData.InnerText)
            }
            catch {
                Throw-WordError ("WordOpenXML part {0} has invalid base64 pkg:binaryData." -f $name)
            }
            $binaryParts++
        }
        else {
            $xmlData = $part.SelectSingleNode('./pkg:xmlData', $namespaces)
            $root = $null
            if ($null -ne $xmlData) {
                foreach ($child in $xmlData.ChildNodes) {
                    if ($child.NodeType -eq [System.Xml.XmlNodeType]::Element) {
                        $root = $child
                        break
                    }
                }
            }
            if ($null -eq $root) {
                Throw-WordError ("WordOpenXML part {0} has no pkg:xmlData element." -f $name)
            }
            $xmlText = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + $root.OuterXml
            $bytes = $utf8.GetBytes($xmlText)
            $xmlParts++
            $parsed = New-Object System.Xml.XmlDocument
            $parsed.PreserveWhitespace = $true
            try {
                $parsed.LoadXml($root.OuterXml)
            }
            catch {
                Throw-WordError ("WordOpenXML part {0} is not valid XML: {1}" -f $name, $_.Exception.Message)
            }
            $xmlDocuments[$partName] = $parsed
        }

        [void]$partNames.Add($partName)
        $entries.Add([pscustomobject]@{ Name = $partName; Bytes = $bytes; ContentType = $contentType })
    }

    $missingRelationships = [System.Collections.Generic.List[string]]::new()
    $relationshipXPath = "//@*[(local-name()='id' or local-name()='embed' or local-name()='link') and namespace-uri()='$relationshipsNamespace']"
    foreach ($pair in $xmlDocuments.GetEnumerator()) {
        if ($pair.Key.EndsWith('.rels', [StringComparison]::OrdinalIgnoreCase)) {
            continue
        }
        $references = $pair.Value.SelectNodes($relationshipXPath)
        if ($null -eq $references -or $references.Count -eq 0) {
            continue
        }
        $slash = $pair.Key.LastIndexOf('/')
        if ($slash -ge 0) {
            $directory = $pair.Key.Substring(0, $slash)
            $fileName = $pair.Key.Substring($slash + 1)
        }
        else {
            $directory = ''
            $fileName = $pair.Key
        }
        $relsName = if ($directory.Length -gt 0) {
            '/{0}/_rels/{1}.rels' -f $directory, $fileName
        }
        else {
            '/_rels/{0}.rels' -f $fileName
        }
        if (-not $partNames.Contains($relsName.TrimStart('/')) -and -not $missingRelationships.Contains($relsName)) {
            $missingRelationships.Add($relsName)
        }
    }

    $contentTypesNamespace = 'http://schemas.openxmlformats.org/package/2006/content-types'
    $contentTypesDocument = New-Object System.Xml.XmlDocument
    $contentTypesRoot = $contentTypesDocument.CreateElement('Types', $contentTypesNamespace)
    [void]$contentTypesDocument.AppendChild($contentTypesRoot)
    foreach ($entry in $entries) {
        $override = $contentTypesDocument.CreateElement('Override', $contentTypesNamespace)
        $override.SetAttribute('PartName', '/' + $entry.Name)
        $override.SetAttribute('ContentType', $entry.ContentType)
        [void]$contentTypesRoot.AppendChild($override)
    }
    $contentTypesBytes = $utf8.GetBytes('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + $contentTypesRoot.OuterXml)

    $outDirectory = [IO.Path]::GetDirectoryName($OutPath)
    if (-not [IO.Directory]::Exists($outDirectory)) {
        [void][IO.Directory]::CreateDirectory($outDirectory)
    }
    $temporaryPath = Join-Path $outDirectory ('.{0}.{1}.tmp' -f [IO.Path]::GetFileName($OutPath), [Guid]::NewGuid().ToString('N'))
    Add-Type -AssemblyName System.IO.Compression | Out-Null
    try {
        $fileStream = [IO.File]::Open($temporaryPath, [IO.FileMode]::CreateNew, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
        try {
            $archive = [System.IO.Compression.ZipArchive]::new($fileStream, [IO.Compression.ZipArchiveMode]::Create, $false)
            try {
                $contentTypesEntry = $archive.CreateEntry('[Content_Types].xml', [IO.Compression.CompressionLevel]::Optimal)
                $contentTypesStream = $contentTypesEntry.Open()
                try {
                    $contentTypesStream.Write($contentTypesBytes, 0, $contentTypesBytes.Length)
                }
                finally {
                    $contentTypesStream.Dispose()
                }
                foreach ($entry in $entries) {
                    $zipEntry = $archive.CreateEntry($entry.Name, [IO.Compression.CompressionLevel]::Optimal)
                    $stream = $zipEntry.Open()
                    try {
                        $stream.Write($entry.Bytes, 0, $entry.Bytes.Length)
                    }
                    finally {
                        $stream.Dispose()
                    }
                }
            }
            finally {
                $archive.Dispose()
            }
        }
        finally {
            $fileStream.Dispose()
        }
        if ([IO.File]::Exists($OutPath)) {
            [IO.File]::Replace($temporaryPath, $OutPath, [NullString]::Value)
        }
        else {
            [IO.File]::Move($temporaryPath, $OutPath)
        }
    }
    catch {
        if ([IO.File]::Exists($temporaryPath)) {
            try { [IO.File]::Delete($temporaryPath) } catch { }
        }
        throw
    }

    return [pscustomobject]@{
        Parts = $entries.Count
        XmlParts = $xmlParts
        BinaryParts = $binaryParts
        MissingRelationshipParts = $missingRelationships.ToArray()
    }
}

function Get-OperationHint {
    param(
        $Operation,
        [string]$Name
    )
    $value = Get-PropertyOrNull $Operation $Name
    if ($null -ne $value) {
        return ,$value
    }
    $hint = Get-PropertyOrNull $Operation 'hint'
    if ($null -ne $hint) {
        $hintValue = Get-PropertyOrNull $hint $Name
        if ($null -ne $hintValue) {
            return ,$hintValue
        }
    }
    return $null
}

function Get-Occurrence {
    param($Operation)
    $occurrence = 1
    $value = Get-OperationHint $Operation 'occurrence'
    if ($null -ne $value) {
        $occurrence = [int]$value
    }
    if ($occurrence -lt 1) {
        Throw-WordError 'occurrence must be >= 1.' 'WORD_OP_FAILED'
    }
    return $occurrence
}

function Get-OperationRange {
    param(
        $Document,
        $Operation,
        [bool]$ExcludeEndMarker
    )
    $paragraphIndex = Get-OperationHint $Operation 'paragraphIndex'
    if ($null -ne $paragraphIndex) {
        $paragraphRange = Invoke-WordCall 'paragraph range' { $Document.Paragraphs.Item([int]$paragraphIndex + 1).Range }
        $range = Invoke-WordCall 'paragraph range duplicate' { $paragraphRange.Duplicate }
        if ($ExcludeEndMarker) {
            Invoke-WordCall 'paragraph range trim' { $range.End = $range.End - 1; $true } | Out-Null
        }
        return ,$range
    }

    $tableIndex = Get-OperationHint $Operation 'tableIndex'
    $rowIndex = Get-OperationHint $Operation 'rowIndex'
    $cellIndex = Get-OperationHint $Operation 'cellIndex'
    if ($null -ne $tableIndex -and $null -ne $rowIndex -and $null -ne $cellIndex) {
        $table = Invoke-WordCall 'table item' { $Document.Tables.Item([int]$tableIndex + 1) }
        $cell = Invoke-WordCall 'cell item' { $table.Rows.Item([int]$rowIndex + 1).Cells.Item([int]$cellIndex + 1) }
        $range = Invoke-WordCall 'cell range duplicate' { $cell.Range.Duplicate }
        if ($ExcludeEndMarker) {
            Invoke-WordCall 'cell range trim' { $range.End = $range.End - 1; $true } | Out-Null
        }
        return ,$range
    }

    $contentRange = Invoke-WordCall 'document content' { $Document.Content.Duplicate }
    return ,$contentRange
}

function Get-FindRange {
    param(
        $Range,
        [string]$FindText,
        [int]$Occurrence
    )
    if ($FindText.Length -gt 255) {
        Throw-WordError ("Find text is longer than Word's 255 character limit: {0} characters." -f $FindText.Length) 'WORD_OP_FAILED'
    }
    $searchRange = Invoke-WordCall 'find range duplicate' { $Range.Duplicate }
    $find = Invoke-WordCall 'find object' { $searchRange.Find }
    Invoke-WordCall 'find configure' {
        $find.ClearFormatting()
        $find.Text = $FindText
        $find.Forward = $true
        $find.Wrap = 0
        $find.MatchCase = $true
        $find.MatchWholeWord = $false
        $find.MatchWildcards = $false
        $find.MatchSoundsLike = $false
        $find.MatchAllWordForms = $false
        $find.Format = $false
        $true
    } | Out-Null
    for ($foundIndex = 0; $foundIndex -lt $Occurrence; $foundIndex++) {
        $found = [bool](Invoke-WordCall 'find execute' { [bool]$find.Execute() })
        if (-not $found) {
            Throw-WordError ("Find could not locate occurrence {0} of '{1}'." -f $Occurrence, $FindText) 'WORD_OP_FAILED'
        }
    }
    return ,$searchRange
}

function Invoke-ReplaceTextOperation {
    param(
        $Document,
        $Operation
    )
    if ($null -eq (Get-PropertyOrNull $Operation 'text')) {
        Throw-WordError 'replaceText requires text.' 'WORD_OP_FAILED'
    }
    $text = [string]$Operation.text
    $findText = [string](Get-PropertyOrNull $Operation 'find')
    $hasCellHint = ($null -ne (Get-OperationHint $Operation 'cellIndex'))
    $hasParagraphHint = ($null -ne (Get-OperationHint $Operation 'paragraphIndex'))

    if ([string]::IsNullOrEmpty($findText)) {
        if (-not $hasCellHint -and -not $hasParagraphHint) {
            Throw-WordError 'replaceText requires find or a paragraph/cell locator hint.' 'WORD_OP_FAILED'
        }
        $range = Get-OperationRange $Document $Operation $true
        $detail = if ($hasCellHint) { 'cell locator' } else { 'paragraph locator' }
    }
    else {
        $baseRange = Get-OperationRange $Document $Operation $false
        $range = Get-FindRange $baseRange $findText (Get-Occurrence $Operation)
        $detail = "find '$findText'"
    }
    Invoke-WordCall 'replace text' { $range.Text = $text; $true } | Out-Null
    return $detail
}

function Invoke-SetCellOperation {
    param(
        $Document,
        $Operation
    )
    $tableIndex = Get-OperationHint $Operation 'tableIndex'
    $rowIndex = Get-OperationHint $Operation 'rowIndex'
    $cellIndex = Get-OperationHint $Operation 'cellIndex'
    if ($null -eq $tableIndex -or $null -eq $rowIndex -or $null -eq $cellIndex) {
        Throw-WordError 'setCell requires tableIndex, rowIndex and cellIndex hints.' 'WORD_OP_FAILED'
    }
    $table = Invoke-WordCall 'table item' { $Document.Tables.Item([int]$tableIndex + 1) }
    $cell = Invoke-WordCall 'cell item' { $table.Rows.Item([int]$rowIndex + 1).Cells.Item([int]$cellIndex + 1) }
    $range = Invoke-WordCall 'cell range duplicate' { $cell.Range.Duplicate }
    Invoke-WordCall 'cell range trim' { $range.End = $range.End - 1; $true } | Out-Null
    Invoke-WordCall 'set cell text' { $range.Text = [string]$Operation.text; $true } | Out-Null
    return ('table {0} row {1} cell {2}' -f [int]$tableIndex, [int]$rowIndex, [int]$cellIndex)
}

function Invoke-InsertRowOperation {
    param(
        $Document,
        $Operation
    )
    $tableIndex = Get-OperationHint $Operation 'tableIndex'
    if ($null -eq $tableIndex) {
        Throw-WordError 'insertRow requires a tableIndex hint.' 'WORD_OP_FAILED'
    }
    $afterIndex = Get-OperationHint $Operation 'afterRowIndex'
    $beforeIndex = Get-OperationHint $Operation 'beforeRowIndex'
    if ($null -eq $afterIndex -and $null -eq $beforeIndex) {
        $singleIndex = Get-OperationHint $Operation 'rowIndex'
        if ($null -ne $singleIndex) {
            if ($null -ne (Get-PropertyOrNull $Operation 'after')) {
                $afterIndex = $singleIndex
            }
            elseif ($null -ne (Get-PropertyOrNull $Operation 'before')) {
                $beforeIndex = $singleIndex
            }
        }
    }
    if ($null -eq $afterIndex -and $null -eq $beforeIndex) {
        Throw-WordError 'insertRow requires an afterRowIndex or beforeRowIndex hint.' 'WORD_OP_FAILED'
    }

    $cells = @()
    $cellTexts = Get-PropertyOrNull $Operation 'cells'
    if ($null -ne $cellTexts) {
        $cells = @($cellTexts)
    }

    $table = Invoke-WordCall 'table item' { $Document.Tables.Item([int]$tableIndex + 1) }
    $rowCount = [int](Invoke-WordCall 'table row count' { [int]$table.Rows.Count })
    $newRow = $null
    if ($null -ne $beforeIndex) {
        $target = [int]$beforeIndex
        if ($target -lt 0 -or $target -ge $rowCount) {
            Throw-WordError ("insertRow before index {0} is outside a table with {1} rows." -f $target, $rowCount) 'WORD_OP_FAILED'
        }
        $newRow = Invoke-WordCall 'table rows add before' { $table.Rows.Add($table.Rows.Item($target + 1)) }
        $detail = ('table {0} before row {1}' -f [int]$tableIndex, $target)
    }
    else {
        $target = [int]$afterIndex
        if ($target -lt 0 -or $target -ge $rowCount) {
            Throw-WordError ("insertRow after index {0} is outside a table with {1} rows." -f $target, $rowCount) 'WORD_OP_FAILED'
        }
        if ($target -eq ($rowCount - 1)) {
            $newRow = Invoke-WordCall 'table rows add at end' { $table.Rows.Add() }
            $detail = ('table {0} after row {1} (appended)' -f [int]$tableIndex, $target)
        }
        else {
            $newRow = Invoke-WordCall 'table rows add after' { $table.Rows.Add($table.Rows.Item($target + 2)) }
            $detail = ('table {0} after row {1}' -f [int]$tableIndex, $target)
        }
    }

    $cellCount = [int](Invoke-WordCall 'row cell count' { [int]$newRow.Cells.Count })
    if ($cells.Count -gt $cellCount) {
        Throw-WordError ("insertRow got {0} cell texts but the new row has {1} cells." -f $cells.Count, $cellCount) 'WORD_OP_FAILED'
    }
    for ($cellIndex = 0; $cellIndex -lt $cells.Count; $cellIndex++) {
        $cell = Invoke-WordCall 'new row cell item' { $newRow.Cells.Item($cellIndex + 1) }
        $cellRange = Invoke-WordCall 'new row cell range' { $cell.Range.Duplicate }
        Invoke-WordCall 'new row cell trim' { $cellRange.End = $cellRange.End - 1; $true } | Out-Null
        Invoke-WordCall 'new row cell text' { $cellRange.Text = [string]$cells[$cellIndex]; $true } | Out-Null
    }
    return ('{0} ({1} cell texts)' -f $detail, $cells.Count)
}

function Invoke-DeleteRowOperation {
    param(
        $Document,
        $Operation
    )
    $tableIndex = Get-OperationHint $Operation 'tableIndex'
    $rowIndex = Get-OperationHint $Operation 'rowIndex'
    if ($null -eq $tableIndex -or $null -eq $rowIndex) {
        Throw-WordError 'deleteRow requires tableIndex and rowIndex hints.' 'WORD_OP_FAILED'
    }
    $table = Invoke-WordCall 'table item' { $Document.Tables.Item([int]$tableIndex + 1) }
    $row = Invoke-WordCall 'table row item' { $table.Rows.Item([int]$rowIndex + 1) }
    Invoke-WordCall 'table row delete' { $row.Delete(); $true } | Out-Null
    return ('table {0} row {1}' -f [int]$tableIndex, [int]$rowIndex)
}

function Invoke-InsertParagraphsOperation {
    param(
        $Document,
        $Operation
    )
    $paragraphs = @()
    $paragraphTexts = Get-PropertyOrNull $Operation 'paragraphs'
    if ($null -ne $paragraphTexts) {
        $paragraphs = @($paragraphTexts)
    }
    if ($paragraphs.Count -eq 0) {
        return 'no paragraphs requested'
    }
    $afterIndex = Get-OperationHint $Operation 'afterParagraphIndex'
    $beforeIndex = Get-OperationHint $Operation 'beforeParagraphIndex'
    $paragraphCount = [int](Invoke-WordCall 'paragraph count' { [int]$Document.Paragraphs.Count })

    if ($null -ne $beforeIndex) {
        $target = [int]$beforeIndex
        if ($target -lt 0 -or $target -ge $paragraphCount) {
            Throw-WordError ("insertParagraphs before index {0} is outside a document with {1} paragraphs." -f $target, $paragraphCount) 'WORD_OP_FAILED'
        }
        for ($textIndex = $paragraphs.Count - 1; $textIndex -ge 0; $textIndex--) {
            $range = Invoke-WordCall 'paragraph range before' { $Document.Paragraphs.Item($target + 1).Range }
            Invoke-WordCall 'insert paragraph before' { $range.InsertParagraphBefore(); $true } | Out-Null
            $newRange = Invoke-WordCall 'new paragraph range' { $Document.Paragraphs.Item($target + 1).Range.Duplicate }
            Invoke-WordCall 'new paragraph trim' { $newRange.End = $newRange.End - 1; $true } | Out-Null
            Invoke-WordCall 'new paragraph text' { $newRange.Text = [string]$paragraphs[$textIndex]; $true } | Out-Null
        }
        return ('{0} paragraphs before paragraph {1}' -f $paragraphs.Count, $target)
    }

    if ($null -eq $afterIndex) {
        Throw-WordError 'insertParagraphs requires an afterParagraphIndex or beforeParagraphIndex hint.' 'WORD_OP_FAILED'
    }
    $target = [int]$afterIndex
    if ($target -lt 0 -or $target -ge $paragraphCount) {
        Throw-WordError ("insertParagraphs after index {0} is outside a document with {1} paragraphs." -f $target, $paragraphCount) 'WORD_OP_FAILED'
    }
    $currentIndex = $target
    for ($textIndex = 0; $textIndex -lt $paragraphs.Count; $textIndex++) {
        $range = Invoke-WordCall 'paragraph range after' { $Document.Paragraphs.Item($currentIndex + 1).Range }
        Invoke-WordCall 'insert paragraph after' { $range.InsertParagraphAfter(); $true } | Out-Null
        $currentIndex++
        $newRange = Invoke-WordCall 'new paragraph range' { $Document.Paragraphs.Item($currentIndex + 1).Range.Duplicate }
        Invoke-WordCall 'new paragraph trim' { $newRange.End = $newRange.End - 1; $true } | Out-Null
        Invoke-WordCall 'new paragraph text' { $newRange.Text = [string]$paragraphs[$textIndex]; $true } | Out-Null
    }
    return ('{0} paragraphs after paragraph {1}' -f $paragraphs.Count, $target)
}

function Invoke-AddCommentOperation {
    param(
        $Document,
        $Operation
    )
    $baseRange = Get-OperationRange $Document $Operation $false
    $findText = [string](Get-PropertyOrNull $Operation 'find')
    if ([string]::IsNullOrEmpty($findText)) {
        $range = $baseRange
        $detail = 'range locator'
    }
    else {
        $range = Get-FindRange $baseRange $findText (Get-Occurrence $Operation)
        $detail = "find '$findText'"
    }
    $addedText = [string]$Operation.text
    $comment = Invoke-WordCall 'comment add' { $Document.Comments.Add($range, $addedText) }
    $commentCount = [int](Invoke-WordCall 'comments count' { [int]$Document.Comments.Count })
    $commentIndex = $commentCount - 1
    for ($scanIndex = 1; $scanIndex -le $commentCount; $scanIndex++) {
        $candidate = Invoke-WordCall 'comment scan' { $Document.Comments.Item($scanIndex) }
        $candidateText = ([string]$candidate.Range.Text).Trim()
        if ($candidateText -eq $addedText.Trim()) {
            $commentIndex = $scanIndex - 1
            break
        }
    }
    return ('{0}; comment index {1} of {2}' -f $detail, $commentIndex, $commentCount)
}

function Get-CommentByHint {
    param(
        $Document,
        $Operation
    )
    $commentIndex = Get-OperationHint $Operation 'commentId'
    if ($null -eq $commentIndex) {
        Throw-WordError ("{0} requires a commentId hint." -f $Operation.op) 'WORD_OP_FAILED'
    }
    $comment = Invoke-WordCall 'comment item' { $Document.Comments.Item([int]$commentIndex + 1) }
    return ,$comment
}

function Invoke-ReplyCommentOperation {
    param(
        $Document,
        $Operation
    )
    $comment = Get-CommentByHint $Document $Operation
    $reply = Invoke-WordCall 'comment reply add' { $comment.Replies.Add($comment.Scope, [string]$Operation.text) }
    $replyCount = [int](Invoke-WordCall 'comment reply count' { [int]$comment.Replies.Count })
    $commentIndex = [int](Get-OperationHint $Operation 'commentId')
    return ('comment {0}; replies {1}' -f $commentIndex, $replyCount)
}

function Invoke-CommentStateOperation {
    param(
        $Document,
        $Operation,
        [bool]$Done
    )
    $comment = Get-CommentByHint $Document $Operation
    Invoke-WordCall 'comment done set' { $comment.Done = $Done; $true } | Out-Null
    $commentIndex = [int](Get-OperationHint $Operation 'commentId')
    return ('comment {0}; done {1}' -f $commentIndex, $Done.ToString().ToLowerInvariant())
}

function Invoke-DeleteCommentOperation {
    param(
        $Document,
        $Operation
    )
    $comment = Get-CommentByHint $Document $Operation
    Invoke-WordCall 'comment delete' { $comment.Delete(); $true } | Out-Null
    $commentIndex = [int](Get-OperationHint $Operation 'commentId')
    return ('comment {0}' -f $commentIndex)
}

function Invoke-ComOperation {
    param(
        $Document,
        $Operation,
        [int]$Index
    )
    $operationName = [string](Get-PropertyOrNull $Operation 'op')
    if ([string]::IsNullOrEmpty($operationName)) {
        Throw-WordError ("Operation {0} has no op name." -f $Index) 'WORD_OP_FAILED'
    }
    switch ($operationName) {
        'replaceText' { return Invoke-ReplaceTextOperation $Document $Operation }
        'setCell' { return Invoke-SetCellOperation $Document $Operation }
        'insertRow' { return Invoke-InsertRowOperation $Document $Operation }
        'deleteRow' { return Invoke-DeleteRowOperation $Document $Operation }
        'insertParagraphs' { return Invoke-InsertParagraphsOperation $Document $Operation }
        'addComment' { return Invoke-AddCommentOperation $Document $Operation }
        'replyComment' { return Invoke-ReplyCommentOperation $Document $Operation }
        'resolveComment' { return Invoke-CommentStateOperation $Document $Operation $true }
        'reopenComment' { return Invoke-CommentStateOperation $Document $Operation $false }
        'deleteComment' { return Invoke-DeleteCommentOperation $Document $Operation }
        default {
            Throw-WordError ("Unsupported COM operation '{0}' at index {1}. Supported operations: replaceText, setCell, insertRow, deleteRow, insertParagraphs, addComment, replyComment, resolveComment, reopenComment, deleteComment." -f $operationName, $Index) 'WORD_OP_FAILED'
        }
    }
}

function Invoke-StatusCommand {
    param($Params)
    $documentPath = Resolve-RequiredFile ([string](Get-PropertyOrNull $Params 'path')) 'path'
    Initialize-WordApplication
    $document = Get-WordDocument $script:app $documentPath
    $saved = [bool](Invoke-WordCall 'document saved' { [bool]$document.Saved })
    $readOnly = [bool](Invoke-WordCall 'document readonly' { [bool]$document.ReadOnly })
    $trackRevisions = [bool](Invoke-WordCall 'document track revisions' { [bool]$document.TrackRevisions })
    $userName = [string](Invoke-WordCall 'application user name' { [string]$script:app.UserName })
    return [ordered]@{
        ok             = $true
        open           = $script:documentWasOpen
        saved          = $saved
        readOnly       = $readOnly
        trackRevisions = $trackRevisions
        userName       = $userName
        ownedWord      = $script:ownedWord
        wordPid        = $script:wordProcessId
    }
}

function Invoke-SnapshotCommand {
    param($Params)
    $documentPath = Resolve-RequiredFile ([string](Get-PropertyOrNull $Params 'path')) 'path'
    $outPathValue = [string](Get-PropertyOrNull $Params 'outPath')
    if ([string]::IsNullOrWhiteSpace($outPathValue)) {
        Throw-WordError "'outPath' is required."
    }
    $outPath = [IO.Path]::GetFullPath($outPathValue)
    Initialize-WordApplication
    $document = Get-WordDocument $script:app $documentPath
    $flatOpc = [string](Invoke-WordCall 'document word open xml' { [string]$document.WordOpenXML })
    $xmlBytes = [Text.Encoding]::UTF8.GetByteCount($flatOpc)
    $conversion = ConvertTo-FlatOpcPackage $flatOpc $outPath
    return [ordered]@{
        ok                        = $true
        outPath                   = $outPath
        parts                     = $conversion.Parts
        xmlParts                  = $conversion.XmlParts
        binaryParts               = $conversion.BinaryParts
        synthesizedContentTypes  = $true
        missingRelationshipParts  = [object[]]$conversion.MissingRelationshipParts
        xmlBytes                  = $xmlBytes
    }
}

function Assert-OriginalDocument {
    param([string]$Path, [string]$ExpectedHash)
    if ([string]::IsNullOrEmpty($ExpectedHash)) { return }
    if ($ExpectedHash -notmatch '^[a-fA-F0-9]{64}$') { Throw-WordError 'Invalid expected document hash.' }
    # Word may hold a write handle here; the authoritative check is locked after close.
    $stream = [IO.File]::Open($Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, ([IO.FileShare]::ReadWrite -bor [IO.FileShare]::Delete))
    $hash = [Security.Cryptography.SHA256]::Create()
    try { $actual = ([BitConverter]::ToString($hash.ComputeHash($stream))).Replace('-', '') }
    finally { $hash.Dispose(); $stream.Dispose() }
    if ($actual -ine $ExpectedHash) {
        Throw-WordError 'The document changed after verification; refusing to replace it.' 'WORD_DOC_DIRTY'
    }
}

function Invoke-PublishOpenDocument {
    param(
        $Application,
        $Document,
        [string]$DocumentPath,
        [string]$PatchedPath,
        [string]$IfOpen,
        [string]$ExpectedHash
    )
    Initialize-WordState
    $savedWasDirty = $false
    $dirty = -not [bool](Invoke-WordCall 'document saved' { [bool]$document.Saved })
    if ($dirty) {
        if ($ifOpen -eq 'fail') {
            Throw-WordError 'The document has unsaved changes; refusing to replace it.' 'WORD_DOC_DIRTY'
        }
        $savedWasDirty = $true
        Invoke-WordCall 'document save' { $document.Save(); $true } | Out-Null
    }
    Assert-OriginalDocument $documentPath $expectedHash
    # Save at the close itself: edits arriving after the checks must never be discarded.
    Invoke-WordCall 'document close' { $document.Close(-1); $true } | Out-Null
    $document = $null
    Replace-FileSafely $documentPath $patchedPath $expectedHash
    $reopened = $false
    try {
        Invoke-WordCall 'documents reopen' { $application.Documents.Open($documentPath, $false, $false, $false) } | Out-Null
        $reopened = $true
    }
    catch {
        # Word can exit when its last document closes; the replaced file is already correct, so
        # start a fresh instance and leave the document open there for the caller.
        Add-CleanupFailure ("Could not reopen in the running Word instance: {0}" -f $_.Exception.Message)
    }
    if (-not $reopened) {
        try {
            $fresh = New-Object -ComObject Word.Application
            $fresh.Visible = $true
            $fresh.DisplayAlerts = 0
            $fresh.Documents.Open($documentPath, $false, $false, $false) | Out-Null
            $reopened = $true
            $script:app = $fresh
            $script:ownedWord = $false
        }
        catch {
            Throw-WordError ("The file was replaced, but Word could not reopen it: {0}" -f $_.Exception.Message) 'WORD_FAILED'
        }
    }
    return [ordered]@{
        ok            = $true
        action        = 'saved-closed-replaced-reopened'
        reopened      = $reopened
        savedWasDirty = $savedWasDirty
    }
}

function Invoke-PublishCommand {
    param($Params)
    $documentPath = Resolve-RequiredFile ([string](Get-PropertyOrNull $Params 'path')) 'path'
    $patchedPath = Resolve-RequiredFile ([string](Get-PropertyOrNull $Params 'patchedPath')) 'patchedPath'
    if (Test-SamePath $documentPath $patchedPath) {
        Throw-WordError 'patchedPath must differ from path.'
    }
    $ifOpen = [string](Get-PropertyOrNull $Params 'ifOpen')
    if ([string]::IsNullOrEmpty($ifOpen)) {
        $ifOpen = 'fail'
    }
    if ($ifOpen -ne 'fail' -and $ifOpen -ne 'close') {
        Throw-WordError "ifOpen must be 'fail' or 'close'."
    }
    $expectedHash = [string](Get-PropertyOrNull $Params 'expectedHash')

    $application = $null
    try {
        $application = [Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application')
    }
    catch {
        $application = $null
    }

    $document = $null
    if ($null -ne $application) {
        $script:app = $application
        $script:ownedWord = $false
        $script:wordProcessId = Get-WordProcessIdForApplication $application
        $document = Find-OpenWordDocument $application $documentPath
    }

    if ($null -eq $document) {
        Replace-FileSafely $documentPath $patchedPath $expectedHash
        return [ordered]@{
            ok            = $true
            action        = 'replaced'
            reopened      = $false
            savedWasDirty = $false
        }
    }
    return Invoke-PublishOpenDocument $application $document $documentPath $patchedPath $ifOpen $expectedHash

}

function Invoke-ApplyCommand {
    param($Params)
    $documentPath = Resolve-RequiredFile ([string](Get-PropertyOrNull $Params 'path')) 'path'
    $operationsValue = Get-PropertyOrNull $Params 'operations'
    if ($null -eq $operationsValue) {
        Throw-WordError "'operations' is required."
    }
    $operations = @($operationsValue)
    $tracked = $true
    $trackedValue = Get-PropertyOrNull $Params 'tracked'
    if ($null -ne $trackedValue) {
        $tracked = [bool]$trackedValue
    }
    $failedOperation = $null

    Initialize-WordApplication
    # Live apply edits only a document the user already has open; it never opens, saves, or closes one.
    $document = Find-OpenWordDocument $script:app $documentPath
    if ($null -eq $document) {
        Throw-WordError 'The document is not open in Word. Open it in Word first: word apply edits the live document and never saves implicitly.'
    }
    $script:documentWasOpen = $true
    $previousTrackRevisions = [bool](Invoke-WordCall 'track revisions read' { [bool]$document.TrackRevisions })
    Invoke-WordCall 'track revisions set' { $document.TrackRevisions = $tracked; $true } | Out-Null
    $revisionsBefore = [int](Invoke-WordCall 'revisions count' { [int]$document.Revisions.Count })
    $applied = [System.Collections.Generic.List[object]]::new()
    $operationFailure = $null
    try {
        for ($operationIndex = 0; $operationIndex -lt $operations.Count; $operationIndex++) {
            $operation = $operations[$operationIndex]
            $operationName = [string](Get-PropertyOrNull $operation 'op')
            try {
                $detail = Invoke-ComOperation $document $operation $operationIndex
            }
            catch {
                $failedOperation = [ordered]@{ index = $operationIndex; op = $operationName; message = $_.Exception.Message }
                throw ('Operation {0} ({1}) failed: {2}' -f $operationIndex, $operationName, $_.Exception.Message)
            }
            $entry = [ordered]@{
                index = $operationIndex
                op    = $operationName
            }
            if ($null -ne $detail) {
                $entry.detail = [string]$detail
            }
            $applied.Add($entry)
        }
        $revisionsAfter = [int](Invoke-WordCall 'revisions count' { [int]$document.Revisions.Count })
    }
    catch {
        $operationFailure = $_
    }
    finally {
        try {
            Invoke-WordCall 'track revisions restore' { $document.TrackRevisions = $previousTrackRevisions; $true } | Out-Null
        }
        catch {
            Add-CleanupFailure ("Could not restore TrackRevisions: {0}" -f $_.Exception.Message)
        }
    }
    if ($null -ne $operationFailure) {
        # Word has no rollback: operations before the failed one stay in the live buffer, unsaved.
        $documentSaved = $null
        try { $documentSaved = [bool](Invoke-WordCall 'document saved' { [bool]$document.Saved }) } catch { }
        $script:partialApply = [ordered]@{
            completed     = [object[]]$applied.ToArray()
            failed        = $failedOperation
            documentSaved = $documentSaved
        }
        throw $operationFailure
    }

    return [ordered]@{
        ok             = $true
        applied        = [object[]]$applied.ToArray()
        revisionsAdded = ($revisionsAfter - $revisionsBefore)
        saved          = [bool](Invoke-WordCall 'document saved' { [bool]$document.Saved })
    }
}

function Invoke-FieldsCommand {
    param($Params)
    $documentPath = Resolve-RequiredFile ([string](Get-PropertyOrNull $Params 'path')) 'path'
    $save = $false
    $saveValue = Get-PropertyOrNull $Params 'save'
    if ($null -ne $saveValue) {
        $save = [bool]$saveValue
    }

    Initialize-WordApplication
    $document = Get-WordDocument $script:app $documentPath
    $previousTrackRevisions = [bool](Invoke-WordCall 'track revisions read' { [bool]$document.TrackRevisions })
    $bodyFieldCount = [int](Invoke-WordCall 'body field count' { [int]$document.Fields.Count })
    $storyFieldCount = 0
    $updateFailure = $null
    try {
        Invoke-WordCall 'track revisions off' { $document.TrackRevisions = $false; $true } | Out-Null
        Invoke-WordCall 'body fields update' { $null = $document.Fields.Update(); $true } | Out-Null
        $sectionCount = [int](Invoke-WordCall 'section count' { [int]$document.Sections.Count })
        for ($sectionIndex = 1; $sectionIndex -le $sectionCount; $sectionIndex++) {
            for ($storyKind = 1; $storyKind -le 3; $storyKind++) {
                foreach ($isHeader in @($true, $false)) {
                    $story = if ($isHeader) {
                        Invoke-WordCall 'header story' { $document.Sections.Item($sectionIndex).Headers.Item($storyKind) }
                    }
                    else {
                        Invoke-WordCall 'footer story' { $document.Sections.Item($sectionIndex).Footers.Item($storyKind) }
                    }
                    $fields = Invoke-WordCall 'story fields' { ,$story.Range.Fields }
                    $fieldCount = [int](Invoke-WordCall 'story field count' { [int]$fields.Count })
                    $storyFieldCount += $fieldCount
                    Invoke-WordCall 'story fields update' { $null = $fields.Update(); $true } | Out-Null
                }
            }
        }
    }
    catch {
        $updateFailure = $_
    }
    finally {
        try {
            Invoke-WordCall 'track revisions restore' { $document.TrackRevisions = $previousTrackRevisions; $true } | Out-Null
        }
        catch {
            Add-CleanupFailure ("Could not restore TrackRevisions: {0}" -f $_.Exception.Message)
        }
    }
    if ($null -ne $updateFailure) {
        throw $updateFailure
    }

    $saved = $false
    if ($save) {
        Invoke-WordCall 'document save' { $document.Save(); $true } | Out-Null
        $saved = $true
    }
    return [ordered]@{
        ok                     = $true
        bodyFields             = $bodyFieldCount
        storyFields            = $storyFieldCount
        trackRevisionsRestored = $previousTrackRevisions
        saved                  = $saved
    }
}

function Invoke-SaveCommand {
    param($Params)
    $documentPath = Resolve-RequiredFile ([string](Get-PropertyOrNull $Params 'path')) 'path'
    Initialize-WordApplication
    $document = Get-WordDocument $script:app $documentPath
    $wasDirty = -not [bool](Invoke-WordCall 'document saved' { [bool]$document.Saved })
    if ($wasDirty) {
        Invoke-WordCall 'document save' { $document.Save(); $true } | Out-Null
    }
    return [ordered]@{
        ok       = $true
        wasDirty = $wasDirty
        saved    = $true
    }
}

$outcome = $null
$exitCode = 0
try {
    if (-not [IO.File]::Exists($ParamsFile)) {
        Throw-WordError ("Params file does not exist: {0}" -f $ParamsFile)
    }
    $paramsText = [IO.File]::ReadAllText($ParamsFile, [Text.Encoding]::UTF8)
    if ([string]::IsNullOrWhiteSpace($paramsText)) {
        Throw-WordError 'Params file is empty.'
    }
    try {
        $params = $paramsText | ConvertFrom-Json
    }
    catch {
        Throw-WordError ("Params file is not valid JSON: {0}" -f $_.Exception.Message)
    }
    if ($null -eq $params) {
        Throw-WordError 'Params file did not contain a JSON object.'
    }

    switch ($Command) {
        'status' { $outcome = Invoke-StatusCommand $params }
        'snapshot' { $outcome = Invoke-SnapshotCommand $params }
        'publish' { $outcome = Invoke-PublishCommand $params }
        'apply' { $outcome = Invoke-ApplyCommand $params }
        'fields' { $outcome = Invoke-FieldsCommand $params }
        'save' { $outcome = Invoke-SaveCommand $params }
    }
}
catch {
    $script:failed = $true
    $errorObject = [ordered]@{ message = $_.Exception.Message }
    if (-not [string]::IsNullOrEmpty($script:errorCode)) {
        $errorObject.code = $script:errorCode
    }
    if ($null -ne $script:lastComHresult -and $script:lastComHresult -ne 0) {
        $errorObject.hresult = Format-HResult $script:lastComHresult
    }
    if ($null -ne $script:partialApply) {
        $errorObject.partial = $script:partialApply
    }
    $outcome = [ordered]@{
        ok    = $false
        error = $errorObject
    }
    $exitCode = 1
}
finally {
    try {
        if ($script:failed) {
            Close-OpenedDocument -Force $true
        }
        else {
            Close-OpenedDocument
        }
    }
    catch {
        Add-CleanupFailure ("Document cleanup failed: {0}" -f $_.Exception.Message)
    }
    try {
        Restore-WordState
    }
    catch {
        Add-CleanupFailure ("Word state cleanup failed: {0}" -f $_.Exception.Message)
    }
    try {
        Close-WordApplication
    }
    catch {
        Add-CleanupFailure ("Word application cleanup failed: {0}" -f $_.Exception.Message)
    }
    if ($script:pidFileWritten -and -not [string]::IsNullOrEmpty($script:pidFilePath)) {
        try {
            if ([IO.File]::Exists($script:pidFilePath)) {
                [IO.File]::Delete($script:pidFilePath)
            }
        }
        catch { }
    }
}

if ($script:cleanupFailures.Count -gt 0 -and $outcome.ok) {
    $outcome = [ordered]@{
        ok    = $false
        error = [ordered]@{ message = ('Word cleanup failed: ' + ($script:cleanupFailures -join '; ')) }
    }
    $exitCode = 1
}

$outcome.timingsMs = [int][Math]::Round($script:stopwatch.Elapsed.TotalMilliseconds)
[Console]::Out.WriteLine(($outcome | ConvertTo-Json -Depth 20 -Compress))
exit $exitCode
