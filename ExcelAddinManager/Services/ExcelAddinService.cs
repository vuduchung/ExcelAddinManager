using System.Reflection;
using System.Runtime.InteropServices;

namespace ExcelAddinManager.Services;

public sealed class ExcelAddinService
{
    [DllImport("ole32.dll", CharSet = CharSet.Unicode, PreserveSig = true)]
    private static extern int CLSIDFromProgID(string progId, out Guid clsid);

    [DllImport("oleaut32.dll", PreserveSig = true)]
    private static extern int GetActiveObject(ref Guid clsid, IntPtr reserved,
        [MarshalAs(UnmanagedType.IUnknown)] out object instance);

    private static object GetExcelInstance(Type excelType, out bool created)
    {
        created = false;
        int hr = CLSIDFromProgID("Excel.Application", out Guid clsid);
        Marshal.ThrowExceptionForHR(hr);
        hr = GetActiveObject(ref clsid, IntPtr.Zero, out object active);
        if (hr >= 0) return active;
        created = true;
        return Activator.CreateInstance(excelType)
            ?? throw new InvalidOperationException("Không thể khởi chạy Excel.");
    }

    public void Register(string fullPath)
    {
        if (!File.Exists(fullPath)) throw new FileNotFoundException("Không tìm thấy file Add-in.", fullPath);
        Type? excelType = Type.GetTypeFromProgID("Excel.Application");
        if (excelType is null) throw new InvalidOperationException("Không tìm thấy Microsoft Excel trên máy này.");

        object excel = GetExcelInstance(excelType, out bool created);
        try
        {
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

            if (target is null)
            {
                // Excel exposes Add as an IDispatch method. Calling it through dynamic
                // can incorrectly request the "Add" property on some Office builds.
                target = addins.GetType().InvokeMember(
                    "Add",
                    BindingFlags.InvokeMethod | BindingFlags.Public | BindingFlags.Instance,
                    null,
                    addins,
                    new object[] { fullPath, false },
                    System.Globalization.CultureInfo.InvariantCulture);
            }
            target.Installed = true;
            app.DisplayAlerts = true;
        }
        finally
        {
            if (created)
            {
                try { ((dynamic)excel).Quit(); } catch { }
            }
            Marshal.FinalReleaseComObject(excel);
        }
    }

    public void Unregister(string fullPath)
    {
        Type? excelType = Type.GetTypeFromProgID("Excel.Application");
        if (excelType is null) return;
        object excel = GetExcelInstance(excelType, out bool created);
        try
        {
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
        finally
        {
            if (created)
            {
                try { ((dynamic)excel).Quit(); } catch { }
            }
            Marshal.FinalReleaseComObject(excel);
        }
    }
}
