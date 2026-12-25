namespace MosTrainer.Models;

public static class OfficeVersions
{
    public const string Office365 = "365";
    public const string Office2019 = "2019";
    public const string Office2016 = "2016";
    public static IReadOnlyList<string> All { get; } = Array.AsReadOnly(new[] { Office365, Office2019, Office2016 });

    public static string Normalize(string value)
    {
        if (string.IsNullOrWhiteSpace(value)) return Office365;
        return value.Trim().ToLowerInvariant().Replace("microsoft", "").Replace("office", "").Replace("-", "").Replace(" ", "");
    }

    public static bool IsKnown(string value) => All.Contains(Normalize(value));
    public static string Display(string value) => $"Office {Normalize(value)}";
}
