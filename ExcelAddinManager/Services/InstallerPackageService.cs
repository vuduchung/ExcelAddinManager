using ExcelAddinManager.Services;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Drawing;
using System.Drawing.Imaging;

namespace ExcelAddinManager;

internal static class InstallerPackageService
{
    private static readonly byte[] Magic = System.Text.Encoding.ASCII.GetBytes("XLAMPKG1");
    private const int FooterSize = 16;

    private const int RtIcon = 3;
    private const int RtGroupIcon = 14;

    public static void Create(string sourceXlam, string outputExe, string? pngIconPath = null)
    {
        if (!File.Exists(sourceXlam)) throw new FileNotFoundException("Không tìm thấy file .xlam.", sourceXlam);
        if (!string.Equals(Path.GetExtension(sourceXlam), ".xlam", StringComparison.OrdinalIgnoreCase))
            throw new InvalidDataException("Chỉ hỗ trợ đóng gói file .xlam.");

        string stub = Environment.ProcessPath ?? throw new InvalidOperationException("Không xác định được file EXE hiện tại.");
        string fullOutput = Path.GetFullPath(outputExe);
        if (string.Equals(Path.GetFullPath(stub), fullOutput, StringComparison.OrdinalIgnoreCase))
            throw new IOException("Không thể ghi đè lên EXE đang chạy. Hãy chọn tên file đầu ra khác.");

        string tempZip = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".zip");
        string tempExe = fullOutput + "." + Guid.NewGuid().ToString("N") + ".tmp";
        try
        {
            using (var archive = ZipFile.Open(tempZip, ZipArchiveMode.Create))
            {
                archive.CreateEntryFromFile(sourceXlam, "payload/" + Path.GetFileName(sourceXlam), CompressionLevel.NoCompression);
                var info = archive.CreateEntry("package.txt");
                using var writer = new StreamWriter(info.Open());
                writer.WriteLine("Excel Add-in self installer");
            }

            string? outputDirectory = Path.GetDirectoryName(fullOutput);
            if (string.IsNullOrWhiteSpace(outputDirectory)) throw new IOException("Đường dẫn lưu EXE không hợp lệ.");
            Directory.CreateDirectory(outputDirectory);

            File.Copy(stub, tempExe, true);
            if (!string.IsNullOrWhiteSpace(pngIconPath))
            {
                if (!File.Exists(pngIconPath) || !string.Equals(Path.GetExtension(pngIconPath), ".png", StringComparison.OrdinalIgnoreCase))
                    throw new InvalidDataException("Ảnh biểu tượng phải là file PNG hợp lệ.");
                ApplyPngIcon(tempExe, pngIconPath);
            }

            using (var output = new FileStream(tempExe, FileMode.Append, FileAccess.Write, FileShare.None))
            using (var input = new FileStream(tempZip, FileMode.Open, FileAccess.Read, FileShare.Read))
            {
                input.CopyTo(output);
                Span<byte> footer = stackalloc byte[FooterSize];
                BitConverter.TryWriteBytes(footer[..8], input.Length);
                Magic.CopyTo(footer[8..]);
                output.Write(footer);
                output.Flush(true);
            }

            if (File.Exists(fullOutput)) File.Delete(fullOutput);
            File.Move(tempExe, fullOutput);
        }
        finally
        {
            TryDelete(tempZip);
            TryDelete(tempExe);
        }
    }

    private static void ApplyPngIcon(string exePath, string pngPath)
    {
        byte[] pngBytes;
        using (var source = Image.FromFile(pngPath))
        using (var bitmap = new Bitmap(256, 256, PixelFormat.Format32bppArgb))
        using (var graphics = Graphics.FromImage(bitmap))
        using (var memory = new MemoryStream())
        {
            graphics.Clear(Color.Transparent);
            graphics.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;
            graphics.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.HighQuality;
            graphics.PixelOffsetMode = System.Drawing.Drawing2D.PixelOffsetMode.HighQuality;
            double scale = Math.Min(256.0 / source.Width, 256.0 / source.Height);
            int width = Math.Max(1, (int)Math.Round(source.Width * scale));
            int height = Math.Max(1, (int)Math.Round(source.Height * scale));
            graphics.DrawImage(source, (256 - width) / 2, (256 - height) / 2, width, height);
            bitmap.Save(memory, ImageFormat.Png);
            pngBytes = memory.ToArray();
        }

        // Windows ICO resource: one PNG-compressed 256x256 icon image.
        byte[] group = new byte[20];
        BitConverter.GetBytes((ushort)1).CopyTo(group, 2); // image type
        BitConverter.GetBytes((ushort)1).CopyTo(group, 4); // image count
        group[6] = 0; group[7] = 0; // 256x256
        BitConverter.GetBytes((ushort)1).CopyTo(group, 10); // planes
        BitConverter.GetBytes((ushort)32).CopyTo(group, 12); // bit depth
        BitConverter.GetBytes((uint)pngBytes.Length).CopyTo(group, 14);
        BitConverter.GetBytes((ushort)1).CopyTo(group, 18); // RT_ICON resource ID

        IntPtr update = BeginUpdateResource(exePath, false);
        if (update == IntPtr.Zero)
            throw new InvalidOperationException("Không thể mở tài nguyên EXE để gắn icon. Win32: " + Marshal.GetLastWin32Error());

        bool committed = false;
        try
        {
            IntPtr id = new IntPtr(1);
            if (!UpdateResource(update, new IntPtr(RtIcon), id, 0, pngBytes, (uint)pngBytes.Length))
                throw new InvalidOperationException("Không thể ghi ảnh icon vào EXE. Win32: " + Marshal.GetLastWin32Error());
            if (!UpdateResource(update, new IntPtr(RtGroupIcon), id, 0, group, (uint)group.Length))
                throw new InvalidOperationException("Không thể cập nhật nhóm icon trong EXE. Win32: " + Marshal.GetLastWin32Error());
            if (!EndUpdateResource(update, false))
                throw new InvalidOperationException("Không thể lưu icon vào EXE. Win32: " + Marshal.GetLastWin32Error());
            committed = true;
        }
        finally
        {
            if (!committed)
                EndUpdateResource(update, true);
        }
    }

    [DllImport("kernel32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    private static extern IntPtr BeginUpdateResource(string fileName, bool deleteExistingResources);

    [DllImport("kernel32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool UpdateResource(IntPtr update, IntPtr type, IntPtr name, ushort language, byte[] data, uint dataSize);

    [DllImport("kernel32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool EndUpdateResource(IntPtr update, bool discard);

    public static bool TryInstallEmbeddedPackage()
    {
        string? exe = Environment.ProcessPath;
        if (string.IsNullOrWhiteSpace(exe)) return false;

        using var file = new FileStream(exe, FileMode.Open, FileAccess.Read, FileShare.Read);
        if (file.Length < FooterSize) return false;

        file.Position = file.Length - FooterSize;
        Span<byte> footer = stackalloc byte[FooterSize];
        file.ReadExactly(footer);
        if (!footer[8..].SequenceEqual(Magic)) return false;

        long zipLength = BitConverter.ToInt64(footer[..8]);
        long zipStart = file.Length - FooterSize - zipLength;
        if (zipLength <= 0 || zipStart < 0) throw new InvalidDataException("Gói cài đặt EXE bị hỏng.");

        using var packageStream = new BoundedReadStream(file, zipStart, zipLength);
        using var archive = new ZipArchive(packageStream, ZipArchiveMode.Read, true);
        var payload = archive.Entries.FirstOrDefault(e =>
            e.FullName.StartsWith("payload/", StringComparison.OrdinalIgnoreCase) &&
            e.FullName.EndsWith(".xlam", StringComparison.OrdinalIgnoreCase));
        if (payload is null) throw new InvalidDataException("Không tìm thấy file .xlam trong gói cài đặt.");

        string fileName = Path.GetFileName(payload.FullName);
        if (string.IsNullOrWhiteSpace(fileName) || !fileName.EndsWith(".xlam", StringComparison.OrdinalIgnoreCase))
            throw new InvalidDataException("File Add-in trong gói không hợp lệ.");

        string addinsFolder = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "Microsoft", "AddIns");
        Directory.CreateDirectory(addinsFolder);
        string destination = Path.Combine(addinsFolder, fileName);
        string staging = Path.Combine(addinsFolder, Guid.NewGuid().ToString("N") + ".installing");

        try
        {
            using (var source = payload.Open())
            using (var target = new FileStream(staging, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                source.CopyTo(target);

            if (File.Exists(destination))
            {
                string backup = destination + ".backup";
                if (File.Exists(backup)) File.Delete(backup);
                File.Replace(staging, destination, backup, true);
                TryDelete(backup);
            }
            else
            {
                File.Move(staging, destination);
            }
        }
        finally
        {
            TryDelete(staging);
        }

        new ExcelAddinService().Register(destination);
        MessageBox.Show(
            "Đã chép file Add-in vào:\\n" + destination +
            "\\n\\nĐã gửi yêu cầu đăng ký/kích hoạt trong Excel.",
            "Cài đặt Excel Add-in",
            MessageBoxButtons.OK,
            MessageBoxIcon.Information);
        return true;
    }

    private static void TryDelete(string path)
    {
        try { if (File.Exists(path)) File.Delete(path); } catch { }
    }

    private sealed class BoundedReadStream : Stream
    {
        private readonly Stream _inner;
        private readonly long _start;
        private readonly long _length;
        private long _position;

        public BoundedReadStream(Stream inner, long start, long length)
        {
            if (!inner.CanRead || !inner.CanSeek) throw new ArgumentException("Stream không hỗ trợ đọc/seek.", nameof(inner));
            if (start < 0 || length < 0 || start + length > inner.Length) throw new ArgumentOutOfRangeException(nameof(length));
            _inner = inner;
            _start = start;
            _length = length;
            _inner.Position = _start;
        }

        public override bool CanRead => true;
        public override bool CanSeek => true;
        public override bool CanWrite => false;
        public override long Length => _length;
        public override long Position
        {
            get => _position;
            set => Seek(value, SeekOrigin.Begin);
        }

        public override int Read(byte[] buffer, int offset, int count)
        {
            long remaining = _length - _position;
            if (remaining <= 0) return 0;
            int allowed = (int)Math.Min(count, remaining);
            _inner.Position = _start + _position;
            int read = _inner.Read(buffer, offset, allowed);
            _position += read;
            return read;
        }

        public override int Read(Span<byte> buffer)
        {
            long remaining = _length - _position;
            if (remaining <= 0) return 0;
            int allowed = (int)Math.Min(buffer.Length, remaining);
            _inner.Position = _start + _position;
            int read = _inner.Read(buffer[..allowed]);
            _position += read;
            return read;
        }

        public override long Seek(long offset, SeekOrigin origin)
        {
            long next = origin switch
            {
                SeekOrigin.Begin => offset,
                SeekOrigin.Current => _position + offset,
                SeekOrigin.End => _length + offset,
                _ => throw new ArgumentOutOfRangeException(nameof(origin))
            };
            if (next < 0 || next > _length) throw new IOException("Vị trí seek nằm ngoài gói dữ liệu.");
            _position = next;
            return _position;
        }

        public override void Flush() { }
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }
}
