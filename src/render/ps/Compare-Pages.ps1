param(
    [Parameter(Mandatory = $true)]
    [string]$PairsPath
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
Add-Type -TypeDefinition @'
using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Runtime.InteropServices;

public sealed class DocxPageComparison {
    public int ChangedPixels { get; set; }
    public double Ratio { get; set; }
    public int Left { get; set; }
    public int Top { get; set; }
    public int Right { get; set; }
    public int Bottom { get; set; }
}

public static class DocxPageComparator {
    private const int Tolerance = 16;

    private static Bitmap LoadArgb(string path) {
        Bitmap source = new Bitmap(path);
        if (source.PixelFormat == PixelFormat.Format32bppArgb) {
            return source;
        }

        Bitmap normalized = new Bitmap(source.Width, source.Height, PixelFormat.Format32bppArgb);
        try {
            using (Graphics graphics = Graphics.FromImage(normalized)) {
                graphics.DrawImageUnscaled(source, 0, 0);
            }
            source.Dispose();
            return normalized;
        }
        catch {
            normalized.Dispose();
            source.Dispose();
            throw;
        }
    }

    public static DocxPageComparison Compare(string leftPath, string rightPath, string outputPath) {
        using (Bitmap left = LoadArgb(leftPath))
        using (Bitmap right = LoadArgb(rightPath)) {
            int width = Math.Max(left.Width, right.Width);
            int height = Math.Max(left.Height, right.Height);
            using (Bitmap diff = new Bitmap(width, height, PixelFormat.Format32bppArgb)) {
                Rectangle leftRectangle = new Rectangle(0, 0, left.Width, left.Height);
                Rectangle rightRectangle = new Rectangle(0, 0, right.Width, right.Height);
                Rectangle diffRectangle = new Rectangle(0, 0, width, height);
                BitmapData leftData = null;
                BitmapData rightData = null;
                BitmapData diffData = null;
                int changedPixels = 0;
                int minX = width;
                int minY = height;
                int maxX = -1;
                int maxY = -1;
                try {
                    leftData = left.LockBits(leftRectangle, ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
                    rightData = right.LockBits(rightRectangle, ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
                    diffData = diff.LockBits(diffRectangle, ImageLockMode.WriteOnly, PixelFormat.Format32bppArgb);
                    byte[] leftRow = new byte[Math.Abs(leftData.Stride)];
                    byte[] rightRow = new byte[Math.Abs(rightData.Stride)];
                    byte[] diffRow = new byte[Math.Abs(diffData.Stride)];

                    for (int y = 0; y < height; y++) {
                        bool leftInsideY = y < left.Height;
                        bool rightInsideY = y < right.Height;
                        if (leftInsideY) {
                            Marshal.Copy(IntPtr.Add(leftData.Scan0, y * leftData.Stride), leftRow, 0, leftRow.Length);
                        }
                        if (rightInsideY) {
                            Marshal.Copy(IntPtr.Add(rightData.Scan0, y * rightData.Stride), rightRow, 0, rightRow.Length);
                        }

                        for (int x = 0; x < width; x++) {
                            bool leftInside = leftInsideY && x < left.Width;
                            bool rightInside = rightInsideY && x < right.Width;
                            int index = x * 4;
                            int leftBlue = leftInside ? leftRow[index] : 255;
                            int leftGreen = leftInside ? leftRow[index + 1] : 255;
                            int leftRed = leftInside ? leftRow[index + 2] : 255;
                            int leftAlpha = leftInside ? leftRow[index + 3] : 255;
                            int rightBlue = rightInside ? rightRow[index] : 255;
                            int rightGreen = rightInside ? rightRow[index + 1] : 255;
                            int rightRed = rightInside ? rightRow[index + 2] : 255;
                            int rightAlpha = rightInside ? rightRow[index + 3] : 255;
                            bool changed = !leftInside || !rightInside ||
                                Math.Abs(leftBlue - rightBlue) > Tolerance ||
                                Math.Abs(leftGreen - rightGreen) > Tolerance ||
                                Math.Abs(leftRed - rightRed) > Tolerance ||
                                Math.Abs(leftAlpha - rightAlpha) > Tolerance;
                            int baseBlue = leftInside ? leftBlue : rightBlue;
                            int baseGreen = leftInside ? leftGreen : rightGreen;
                            int baseRed = leftInside ? leftRed : rightRed;

                            if (changed) {
                                changedPixels++;
                                minX = Math.Min(minX, x);
                                minY = Math.Min(minY, y);
                                maxX = Math.Max(maxX, x);
                                maxY = Math.Max(maxY, y);
                                diffRow[index] = (byte)Math.Floor(baseBlue * 0.35);
                                diffRow[index + 1] = (byte)Math.Floor(baseGreen * 0.35);
                                diffRow[index + 2] = (byte)(255 - Math.Floor((255 - baseRed) * 0.35));
                            }
                            else {
                                diffRow[index] = (byte)baseBlue;
                                diffRow[index + 1] = (byte)baseGreen;
                                diffRow[index + 2] = (byte)baseRed;
                            }
                            diffRow[index + 3] = 255;
                        }

                        Marshal.Copy(diffRow, 0, IntPtr.Add(diffData.Scan0, y * diffData.Stride), diffRow.Length);
                    }
                }
                finally {
                    if (leftData != null) left.UnlockBits(leftData);
                    if (rightData != null) right.UnlockBits(rightData);
                    if (diffData != null) diff.UnlockBits(diffData);
                }

                if (changedPixels > 0) {
                    string directory = Path.GetDirectoryName(outputPath);
                    if (!String.IsNullOrEmpty(directory)) Directory.CreateDirectory(directory);
                    diff.Save(outputPath, ImageFormat.Png);
                }

                return new DocxPageComparison {
                    ChangedPixels = changedPixels,
                    Ratio = changedPixels / ((double)width * height),
                    Left = minX,
                    Top = minY,
                    Right = maxX,
                    Bottom = maxY
                };
            }
        }
    }
}
'@ -ReferencedAssemblies ([System.Drawing.Bitmap].Assembly.Location) | Out-Null

# Windows PowerShell 5.1 emits a parsed JSON array as one object, so enumerate it explicitly.
$parsedPairs = Get-Content -Raw -Encoding UTF8 -LiteralPath $PairsPath | ConvertFrom-Json
$pairs = @($parsedPairs | ForEach-Object { $_ })
$results = New-Object 'System.Collections.Generic.List[object]'
foreach ($pair in $pairs) {
    $result = [DocxPageComparator]::Compare($pair.left, $pair.right, [IO.Path]::GetFullPath($pair.outPng))
    $bbox = $null
    if ($result.ChangedPixels -gt 0) {
        $bbox = [ordered]@{ left = $result.Left; top = $result.Top; right = $result.Right; bottom = $result.Bottom }
    }
    $results.Add([ordered]@{ changedPixels = $result.ChangedPixels; ratio = $result.Ratio; bbox = $bbox })
}
ConvertTo-Json -InputObject ([object[]]$results.ToArray()) -Depth 4 -Compress
