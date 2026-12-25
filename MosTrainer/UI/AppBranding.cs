namespace MosTrainer.UI;

internal static class AppBranding
{
    private static readonly Lazy<Bitmap> LogoImage = new(() =>
    {
        using var stream = typeof(AppBranding).Assembly.GetManifestResourceStream("MosTrainer.Assets.tin-hoc-can-tho-symbol.png");
        using var image = Image.FromStream(stream);
        return new Bitmap(image);
    });

    public static Image Logo => LogoImage.Value;

    public static Icon CreateIcon()
    {
        using var stream = typeof(AppBranding).Assembly.GetManifestResourceStream("MosTrainer.Assets.tin-hoc-can-tho.ico");
        using var icon = new Icon(stream);
        return (Icon)icon.Clone();
    }
}
