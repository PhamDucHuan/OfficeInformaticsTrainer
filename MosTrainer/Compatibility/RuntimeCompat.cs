global using MosTrainer.Compatibility;

using System.Drawing;
using System.Windows.Forms;

namespace MosTrainer.Compatibility;

public static class RuntimeCompat
{
    public static int Clamp(int value, int minimum, int maximum) { if (minimum > maximum) throw new ArgumentException("Minimum exceeds maximum."); return Math.Min(Math.Max(value, minimum), maximum); }
    public static float Clamp(float value, float minimum, float maximum) { if (minimum > maximum) throw new ArgumentException("Minimum exceeds maximum."); return Math.Min(Math.Max(value, minimum), maximum); }
    public static void Clear(Array array) => Array.Clear(array, 0, array.Length);

    public static string RelativePath(string directory, string path)
    {
#if NETFRAMEWORK
        string root = Path.GetFullPath(directory);
        string target = Path.GetFullPath(path);
        if (!string.Equals(Path.GetPathRoot(root), Path.GetPathRoot(target), StringComparison.OrdinalIgnoreCase)) return target;
        var separators = new[] { Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar };
        var fromParts = root.Substring(Path.GetPathRoot(root).Length).Split(separators, StringSplitOptions.RemoveEmptyEntries);
        var toParts = target.Substring(Path.GetPathRoot(target).Length).Split(separators, StringSplitOptions.RemoveEmptyEntries);
        int common = 0;
        while (common < fromParts.Length && common < toParts.Length && string.Equals(fromParts[common], toParts[common], StringComparison.OrdinalIgnoreCase)) common++;
        string relative = string.Join(Path.DirectorySeparatorChar.ToString(), Enumerable.Repeat("..", fromParts.Length - common).Concat(toParts.Skip(common)));
        if (relative.Length == 0) return ".";
        if (target.EndsWith(Path.DirectorySeparatorChar.ToString()) || target.EndsWith(Path.AltDirectorySeparatorChar.ToString())) relative += Path.DirectorySeparatorChar;
        return relative;
#else
        return Path.GetRelativePath(directory, path);
#endif
    }

    public static void MoveOverwrite(string source, string destination)
    {
#if NETFRAMEWORK
        if (File.Exists(destination)) File.Replace(source, destination, null);
        else File.Move(source, destination);
#else
        File.Move(source, destination, true);
#endif
    }

    public static IEnumerable<string> SafeDirectories(string root)
    {
        var pending = new Stack<string>(); pending.Push(root);
        while (pending.Count > 0)
            foreach (string directory in Directory.EnumerateDirectories(pending.Pop()))
                if ((File.GetAttributes(directory) & FileAttributes.ReparsePoint) == 0) { yield return directory; pending.Push(directory); }
    }

    public static IEnumerable<string> SafeFiles(string root) => new[] { root }.Concat(SafeDirectories(root)).SelectMany(Directory.EnumerateFiles)
        .Where(file => (File.GetAttributes(file) & FileAttributes.ReparsePoint) == 0);
}

public static class UiScale
{
#if NETFRAMEWORK
    private static readonly Lazy<int> SystemDpi = new(() => { using var graphics = Graphics.FromHwnd(IntPtr.Zero); return (int)Math.Round(graphics.DpiX); });
    public static int Dpi(Control control) => SystemDpi.Value;
    public static int Pixels(Control control, int logical) => (int)Math.Round(logical * Dpi(control) / 96.0);
#else
    public static int Dpi(Control control) => control.DeviceDpi;
    public static int Pixels(Control control, int logical) => control.LogicalToDeviceUnits(logical);
#endif
}

public sealed class CueTextBox : TextBox
{
#if NETFRAMEWORK
    private string _placeholder = "";
    public string PlaceholderText { get => _placeholder; set { _placeholder = value ?? ""; ApplyCue(); } }
    [System.Runtime.InteropServices.DllImport("user32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode)]
    private static extern IntPtr SendMessage(IntPtr window, uint message, IntPtr wParam, string text);
    protected override void OnHandleCreated(EventArgs e) { base.OnHandleCreated(e); ApplyCue(); }
    private void ApplyCue() { if (IsHandleCreated) SendMessage(Handle, 0x1501, new IntPtr(1), _placeholder); }
#endif
}
