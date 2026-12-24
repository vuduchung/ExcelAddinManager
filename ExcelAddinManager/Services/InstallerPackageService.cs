using System.IO.Compression;
using System.Runtime.InteropServices;
using ExcelAddinManager.Services;

namespace ExcelAddinManager;

internal static class InstallerPackageService
{
    private static readonly byte[] Magic = System.Text.Encoding.ASCII.GetBytes("XLAMPKG1");
    private const int FooterSize = 16;

    public static void Create(string sourceXlam, string outputExe)
    {
        if (!File.Exists(sourceXlam)) throw new FileNotFoundException("Không tìm thấy file .xlam.", sourceXlam);
        string stub = Environment.ProcessPath ?? throw new InvalidOperationException("Không xác định được file EXE hiện tại.");
        string tempZip = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".zip");
        try
        {
            using (var archive = ZipFile.Open(tempZip, ZipArchiveMode.Create))
            {
                archive.CreateEntryFromFile(sourceXlam, "payload/" + Path.GetFileName(sourceXlam), CompressionLevel.NoCompression);
                var info = archive.CreateEntry("package.txt");
                using var writer = new StreamWriter(info.Open());
                writer.WriteLine("Excel Add-in self installer");
            }

            File.Copy(stub, outputExe, true);
            using var output = new FileStream(outputExe, FileMode.Append, FileAccess.Write, FileShare.None);
            using var input = new FileStream(tempZip, FileMode.Open, FileAccess.Read, FileShare.Read);
            input.CopyTo(output);
            Span<byte> footer = stackalloc byte[FooterSize];
            BitConverter.TryWriteBytes(footer[..8], input.Length);
            Magic.CopyTo(footer[8..]);
            output.Write(footer);
        }
        finally
        {
            try { if (File.Exists(tempZip)) File.Delete(tempZip); } catch { }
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

        file.Position = zipStart;
        using var archive = new ZipArchive(file, ZipArchiveMode.Read, true);
        var payload = archive.Entries.FirstOrDefault(e => e.FullName.StartsWith("payload/", StringComparison.OrdinalIgnoreCase));
        if (payload is null) throw new InvalidDataException("Không tìm thấy file .xlam trong gói cài đặt.");
        string fileName = Path.GetFileName(payload.FullName);
        if (string.IsNullOrWhiteSpace(fileName) || !fileName.EndsWith(".xlam", StringComparison.OrdinalIgnoreCase))
            throw new InvalidDataException("File Add-in trong gói không hợp lệ.");

        string addinsFolder = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "Microsoft", "AddIns");
        Directory.CreateDirectory(addinsFolder);
        string destination = Path.Combine(addinsFolder, fileName);
        string staging = destination + ".installing";
        using (var source = payload.Open())
        using (var target = new FileStream(staging, FileMode.Create, FileAccess.Write, FileShare.None))
            source.CopyTo(target);
        if (File.Exists(destination)) File.Delete(destination);
        File.Move(staging, destination);

        new ExcelAddinService().Register(destination);
        MessageBox.Show(
            "Đã cài đặt Add-in thành công.\n\nFile đã được chép vào:\n" + destination + "\n\nAdd-in đã được đăng ký và kích hoạt trong Excel.",
            "Cài đặt Excel Add-in",
            MessageBoxButtons.OK,
            MessageBoxIcon.Information);
        return true;
    }
}
