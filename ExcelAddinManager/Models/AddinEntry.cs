namespace ExcelAddinManager.Models;

public sealed class AddinEntry
{
    public string Name { get; set; } = "";
    public string FilePath { get; set; } = "";
    public DateTime AddedAt { get; set; } = DateTime.Now;
    public bool Enabled { get; set; } = true;
}
