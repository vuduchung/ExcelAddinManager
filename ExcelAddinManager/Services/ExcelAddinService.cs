using System.Runtime.InteropServices;

namespace ExcelAddinManager.Services;

public sealed class ExcelAddinService
{
    public void Register(string fullPath)
    {
        if (!File.Exists(fullPath)) throw new FileNotFoundException("Không tìm thấy file Add-in.", fullPath);
        Type? excelType = Type.GetTypeFromProgID("Excel.Application");
        if (excelType is null) throw new InvalidOperationException("Không tìm thấy Microsoft Excel trên máy này.");

        object? excel = null;
        bool created = false;
        try
        {
            try { excel = Marshal.GetActiveObject("Excel.Application"); }
            catch { excel = Activator.CreateInstance(excelType); created = true; }

            if (excel is null) throw new InvalidOperationException("Không thể khởi chạy Excel.");
            dynamic app = excel;
            dynamic addins = app.AddIns;
            dynamic? target = null;
            foreach (dynamic item in addins)
            {
                try
                {
                    if (string.Equals((string)item.FullName, fullPath, StringComparison.OrdinalIgnoreCase))
                    { target = item; break; }
                }
                catch { }
            }

            if (target is null) target = addins.Add(fullPath, false);
            target.Installed = true;
            app.DisplayAlerts = true;
        }
        finally
        {
            if (excel is not null)
            {
                if (created)
                {
                    try { ((dynamic)excel).Quit(); } catch { }
                }
                Marshal.FinalReleaseComObject(excel);
            }
        }
    }

    public void Unregister(string fullPath)
    {
        Type? excelType = Type.GetTypeFromProgID("Excel.Application");
        if (excelType is null) return;
        object? excel = null;
        try
        {
            excel = Marshal.GetActiveObject("Excel.Application");
            dynamic app = excel;
            foreach (dynamic item in app.AddIns)
            {
                try
                {
                    if (string.Equals((string)item.FullName, fullPath, StringComparison.OrdinalIgnoreCase))
                    { item.Installed = false; break; }
                }
                catch { }
            }
        }
        catch (COMException) { }
        finally
        {
            if (excel is not null) Marshal.FinalReleaseComObject(excel);
        }
    }
}
