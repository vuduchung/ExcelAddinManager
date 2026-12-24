namespace ExcelAddinManager;

internal static class Program
{
    [STAThread]
    private static void Main()
    {
        ApplicationConfiguration.Initialize();
        try
        {
            if (InstallerPackageService.TryInstallEmbeddedPackage()) return;
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Không thể cài đặt Add-in.\n\n" + ex.Message,
                "Lỗi cài đặt",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
            return;
        }

        Application.Run(new MainForm());
    }
}
