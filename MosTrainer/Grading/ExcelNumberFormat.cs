using System.Text;
using System.Text.RegularExpressions;

namespace MosTrainer.Grading;

/// <summary>Đọc thuộc tính số từ NumberFormat bất biến của Excel, không đọc ký tự trong literal.</summary>
internal static class ExcelNumberFormat
{
    public static string Mismatch(string format, int? decimals, bool? thousands, string category)
    {
        // Phần thứ tư (nếu có) chỉ dành cho văn bản, không phải giá trị số.
        foreach (string section in SplitSections(format).Take(3))
        {
            var code = new StringBuilder();
            bool decorated = false, fill = false;
            for (int i = 0; i < section.Length; i++)
            {
                char c = section[i];
                if (c == '"')
                {
                    while (++i < section.Length && section[i] != '"')
                        if (!char.IsWhiteSpace(section[i]) && "()-+".IndexOf(section[i]) < 0) decorated = true;
                }
                else if (c == '\\')
                {
                    if (++i < section.Length && !char.IsWhiteSpace(section[i]) && "()-+".IndexOf(section[i]) < 0)
                        decorated = true;
                }
                else if (c is '_' or '*')
                {
                    fill |= c == '*';
                    i++; // ký tự padding/fill không phải chữ số thập phân
                }
                else if (c == '[')
                {
                    int end = section.IndexOf(']', i + 1);
                    if (end < 0) return "mã định dạng không hợp lệ";
                    string bracket = section[(i + 1)..end];
                    // Màu và điều kiện số không đổi cách hiển thị Number; tiền tệ/thời gian thì có.
                    decorated |= bracket.Contains('$') || Regex.IsMatch(bracket, "^[hms]+$", RegexOptions.IgnoreCase);
                    i = end;
                }
                else code.Append(c);
            }

            string numeric = code.ToString();
            bool hasDigits = numeric.IndexOfAny(new[] { '0', '#', '?' }) >= 0;
            if (!hasDigits) return category == "number" ? "cần định dạng Number" : "chưa đúng định dạng số theo yêu cầu";
            int decimalPoint = numeric.IndexOf('.');
            string integer = decimalPoint < 0 ? numeric : numeric[..decimalPoint];
            bool grouped = Regex.IsMatch(integer, "[0#?],[0#?]");
            int places = Regex.Match(numeric, @"\.([0#?]+)").Groups[1].Length;
            int lastDigit = numeric.LastIndexOfAny(new[] { '0', '#', '?' });
            bool scaled = numeric[(lastDigit + 1)..].Contains(',');
            bool number = !decorated && !fill && !scaled && Regex.IsMatch(numeric, @"^[0#?,.\s()+-]+$");

            if (category == "number" && !number) return "cần định dạng Number";
            if (decimals is int expected && places != expected) return $"cần {expected} chữ số thập phân";
            if (thousands is bool separator && grouped != separator)
                return separator ? "cần dấu phân cách hàng nghìn" : "không được dùng dấu phân cách hàng nghìn";
        }
        return null;
    }

    private static List<string> SplitSections(string format)
    {
        var sections = new List<string>();
        var current = new StringBuilder();
        bool quoted = false, escaped = false;
        int brackets = 0;
        foreach (char c in format)
        {
            if (!escaped && c == '"') quoted = !quoted;
            if (!quoted && !escaped && c == '[') brackets++;
            if (!quoted && !escaped && c == ']') brackets--;
            if (c == ';' && !quoted && !escaped && brackets == 0)
            {
                sections.Add(current.ToString());
                current.Clear();
            }
            else current.Append(c);
            escaped = !escaped && c == '\\';
        }
        sections.Add(current.ToString());
        return sections;
    }
}
