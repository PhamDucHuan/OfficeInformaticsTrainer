global using static MosTrainer.UiLanguage;

namespace MosTrainer;

internal static class UiLanguage
{
    private static readonly string SettingsFile = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "MosTrainer", "ui-language.txt");

    public static bool English { get; private set; } = Read();
    public static string Name => L("Tiếng Việt", "English");

    public static string L(string vietnamese, string english) => English ? english : vietnamese;

    public static ComboBox CreateSelector(EventHandler changed)
    {
        var selector = new ComboBox
        {
            DropDownStyle = ComboBoxStyle.DropDownList,
            Width = 126,
            AccessibleName = "Ngôn ngữ / Language"
        };
        selector.Items.AddRange(new object[] { "Tiếng Việt", "English" });
        selector.SelectedIndex = English ? 1 : 0;
        selector.SelectionChangeCommitted += changed;
        return selector;
    }

    public static bool TrySelect(ComboBox selector)
    {
        bool english = selector.SelectedIndex == 1;
        if (English == english) return false;
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(SettingsFile));
            File.WriteAllText(SettingsFile, english ? "en" : "vi");
        }
        catch (Exception error) when (error is IOException or UnauthorizedAccessException)
        {
            selector.SelectedIndex = English ? 1 : 0;
            MessageBox.Show(selector, L("Không lưu được ngôn ngữ đã chọn.", "Could not save the selected language."),
                "MOS Trainer", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return false;
        }
        English = english;
        return true;
    }

    private static bool Read()
    {
        try { return File.Exists(SettingsFile) && File.ReadAllText(SettingsFile).Trim() == "en"; }
        catch (Exception error) when (error is IOException or UnauthorizedAccessException) { return false; }
    }
}
