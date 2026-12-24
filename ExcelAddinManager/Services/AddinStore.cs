using System.Text.Json;
using ExcelAddinManager.Models;

namespace ExcelAddinManager.Services;

public sealed class AddinStore
{
    private readonly string _file = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
        "ExcelAddinManager", "addins.json");

    public List<AddinEntry> Load()
    {
        try
        {
            if (!File.Exists(_file)) return [];
            return JsonSerializer.Deserialize<List<AddinEntry>>(File.ReadAllText(_file)) ?? [];
        }
        catch { return []; }
    }

    public void Save(IEnumerable<AddinEntry> entries)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(_file)!);
        var temp = _file + ".tmp";
        File.WriteAllText(temp, JsonSerializer.Serialize(entries, new JsonSerializerOptions { WriteIndented = true }));
        File.Move(temp, _file, true);
    }
}
