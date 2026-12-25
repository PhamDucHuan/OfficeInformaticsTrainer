namespace MosTrainer.Office;

internal static class OfficeWindowLayout
{
    public static void Place(IntPtr window, Rectangle bounds, bool activate)
    {
        if (window == IntPtr.Zero) return;
        Win32.ShowWindow(window, Win32.SW_RESTORE);
        Win32.SetWindowPos(window, IntPtr.Zero, bounds.Left, bounds.Top, bounds.Width, bounds.Height,
            Win32.SWP_NOZORDER | Win32.SWP_SHOWWINDOW | (activate ? 0 : Win32.SWP_NOACTIVATE));
        if (activate) Win32.SetForegroundWindow(window);
    }

    public static void PlacePowerPoint(object application, object presentation, Rectangle bounds, int dpi)
    {
        dynamic app = application, doc = presentation;
        Com.Item(doc.Windows, 1).Activate();
        app.WindowState = 1;
        double pointsPerPixel = 72.0 / dpi;
        app.Left = bounds.Left * pointsPerPixel;
        app.Top = bounds.Top * pointsPerPixel;
        app.Width = bounds.Width * pointsPerPixel;
        app.Height = bounds.Height * pointsPerPixel;
    }
}
