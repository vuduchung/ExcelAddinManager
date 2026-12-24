Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

$dialog = New-Object System.Windows.Forms.OpenFileDialog
$dialog.Title = "Chọn ảnh PNG làm biểu tượng EXE"
$dialog.Filter = "Ảnh PNG (*.png)|*.png"
$dialog.CheckFileExists = $true
$dialog.Multiselect = $false
$dialog.RestoreDirectory = $true

try {
    if ($dialog.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) {
        exit 0
    }

    $sourcePath = $dialog.FileName
    $outputDir = Join-Path $env:TEMP "ExcelAddinManagerBuild"
    [System.IO.Directory]::CreateDirectory($outputDir) | Out-Null
    $icoPath = Join-Path $outputDir "ExcelAddinManager-custom.ico"

    $source = [System.Drawing.Image]::FromFile($sourcePath)
    try {
        $size = 256
        $bitmap = New-Object System.Drawing.Bitmap($size, $size, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
        try {
            $graphics = [System.Drawing.Graphics]::FromImage($bitmap)
            try {
                $graphics.Clear([System.Drawing.Color]::Transparent)
                $graphics.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
                $graphics.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::HighQuality
                $graphics.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality

                $scale = [Math]::Min($size / $source.Width, $size / $source.Height)
                $width = [Math]::Max(1, [int][Math]::Round($source.Width * $scale))
                $height = [Math]::Max(1, [int][Math]::Round($source.Height * $scale))
                $x = [int](($size - $width) / 2)
                $y = [int](($size - $height) / 2)
                $graphics.DrawImage($source, $x, $y, $width, $height)
            }
            finally { $graphics.Dispose() }

            $memory = New-Object System.IO.MemoryStream
            try {
                $bitmap.Save($memory, [System.Drawing.Imaging.ImageFormat]::Png)
                $pngBytes = $memory.ToArray()
            }
            finally { $memory.Dispose() }
        }
        finally { $bitmap.Dispose() }
    }
    finally { $source.Dispose() }

    # ICO directory header + one 256x256 PNG-compressed icon entry.
    $stream = [System.IO.File]::Create($icoPath)
    try {
        $writer = New-Object System.IO.BinaryWriter($stream)
        try {
            $writer.Write([UInt16]0)
            $writer.Write([UInt16]1)
            $writer.Write([UInt16]1)
            $writer.Write([Byte]0)
            $writer.Write([Byte]0)
            $writer.Write([Byte]0)
            $writer.Write([Byte]0)
            $writer.Write([UInt16]1)
            $writer.Write([UInt16]32)
            $writer.Write([UInt32]$pngBytes.Length)
            $writer.Write([UInt32]22)
            $writer.Write($pngBytes)
        }
        finally { $writer.Dispose() }
    }
    finally { $stream.Dispose() }

    [Console]::WriteLine($icoPath)
}
catch {
    [Console]::Error.WriteLine("Không thể chuyển PNG thành ICO: " + $_.Exception.Message)
    exit 1
}
finally {
    $dialog.Dispose()
}
