using System.Drawing.Drawing2D;

namespace MosTrainer.UI;

internal static class OfficeAppIcons
{
    private static readonly Lazy<Image> Word = new(() => Load("word"));
    private static readonly Lazy<Image> Excel = new(() => Load("excel"));
    private static readonly Lazy<Image> PowerPoint = new(() => Load("powerpoint"));

    public static Image For(string app) => app?.ToLowerInvariant() switch
    {
        "word" => Word.Value,
        "excel" => Excel.Value,
        "powerpoint" or "ppt" => PowerPoint.Value,
        _ => null
    };

    private static Image Load(string app)
    {
        using var stream = typeof(OfficeAppIcons).Assembly.GetManifestResourceStream($"MosTrainer.Assets.office-{app}.png");
        using var source = Image.FromStream(stream);
        return new Bitmap(source);
    }

    public static void Draw(Graphics graphics, Image image, Rectangle bounds)
    {
        var scale = Math.Min((double)bounds.Width / image.Width, (double)bounds.Height / image.Height);
        var width = (int)Math.Round(image.Width * scale);
        var height = (int)Math.Round(image.Height * scale);
        var destination = new Rectangle(bounds.X + (bounds.Width - width) / 2, bounds.Y + (bounds.Height - height) / 2, width, height);
        var state = graphics.Save();
        graphics.InterpolationMode = InterpolationMode.HighQualityBicubic;
        graphics.DrawImage(image, destination);
        graphics.Restore(state);
    }
}
