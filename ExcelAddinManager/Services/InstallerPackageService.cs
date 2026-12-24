using ExcelAddinManager.Services;
using System.IO.Compression;

namespace ExcelAddinManager;

internal static class InstallerPackageService
{
    private static readonly byte[] Magic = System.Text.Encoding.ASCII.GetBytes("XLAMPKG1");
    private const int FooterSize = 16;

    public static void Create(string sourceXlam, string outputExe)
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
            "Đã chép file Add-in vào:\n" + destination +
            "\n\nĐã gửi yêu cầu đăng ký/kích hoạt trong Excel.",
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
