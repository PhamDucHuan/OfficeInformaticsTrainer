namespace MosTrainer.UI;

internal static class Theme
{
    public static readonly Color Brand = Color.FromArgb(0x1F, 0x4E, 0x79);
    public static readonly Color BrandLight = Color.FromArgb(0xD6, 0xE4, 0xF0);
    public static readonly Color Pass = Color.FromArgb(0x1E, 0x7B, 0x34);
    public static readonly Color Fail = Color.FromArgb(0xC0, 0x39, 0x2B);
    public static readonly Color Toolbar = Color.FromArgb(0xF0, 0xF3, 0xF7);

    public static string Clock(TimeSpan t) => $"{(int)t.TotalMinutes:00}:{t.Seconds:00}";
}
