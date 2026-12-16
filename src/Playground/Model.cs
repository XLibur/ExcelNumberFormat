using System.Globalization;
using System.Text;

namespace Playground;

public enum ValueKind { Number, DateTime, Duration, Text }

public record Example(string Category, string Format, ValueKind Kind, string Value, string? Note = null);

public record CultureChoice(string Tag, string Label)
{
    public CultureInfo Culture => Tag.Length == 0 ? CultureInfo.InvariantCulture : CultureInfo.GetCultureInfo(Tag);

    public static readonly CultureChoice[] All =
    [
        new("", "Invariant"),
        new("en-US", "en-US"),
        new("en-GB", "en-GB"),
        new("de-DE", "de-DE"),
        new("fr-FR", "fr-FR"),
        new("es-ES", "es-ES"),
        new("pt-BR", "pt-BR"),
        new("ru-RU", "ru-RU"),
        new("tr-TR", "tr-TR"),
        new("ja-JP", "ja-JP"),
        new("zh-CN", "zh-CN"),
    ];

    public static CultureChoice Find(string? tag) => All.FirstOrDefault(c => c.Tag == tag) ?? All[0];
}

public static class Examples
{
    public static readonly Example[] All =
    [
        new("Numbers", "0.00", ValueKind.Number, "1234.5678"),
        new("Numbers", "#,##0.00", ValueKind.Number, "1234.5678", "Thousands separator."),
        new("Numbers", "000000", ValueKind.Number, "42", "Zero padding."),
        new("Numbers", "#,##0,\"k\"", ValueKind.Number, "1234567", "A trailing comma divides by 1000."),
        new("Percent", "0%", ValueKind.Number, "0.256"),
        new("Percent", "0.0%", ValueKind.Number, "0.256"),
        new("Scientific", "0.00E+00", ValueKind.Number, "1234.5678"),
        new("Fractions", "# ?/?", ValueKind.Number, "1.5"),
        new("Fractions", "0/8", ValueKind.Number, "0.125", "A fixed denominator."),
        new("Fractions", "# ??/??", ValueKind.Number, "0.12"),
        new("Currency", "$#,##0.00", ValueKind.Number, "1234.5"),
        new("Currency", "[$$-409]#,##0.00", ValueKind.Number, "1234.5", "A locale code sets the currency symbol."),
        new("Sections and conditions", "0;(0)", ValueKind.Number, "-5", "The second section is for negative numbers."),
        new("Sections and conditions", "0;-0;\"zero\"", ValueKind.Number, "0", "The third section is for zero."),
        new("Sections and conditions", "[>=100]\"big\";\"small\"", ValueKind.Number, "150"),
        new("Sections and conditions", "[>=100]\"big\";\"small\"", ValueKind.Number, "50"),
        new("Sections and conditions", "[Red]0.0;[Blue]0.0", ValueKind.Number, "-3.5", "Colour tags are parsed but never appear in the text."),
        new("Text section", ";;;\"Text: \"@", ValueKind.Text, "abc", "The fourth section is for text."),
        new("Dates", "yyyy-mm-dd", ValueKind.DateTime, "2024-07-25T14:30:00"),
        new("Dates", "dddd, mmmm d, yyyy", ValueKind.DateTime, "2024-07-25T14:30:00", "Try another culture."),
        new("Dates", "d-mmm-yy h:mm", ValueKind.DateTime, "2024-07-25T06:30:00"),
        new("Dates", "yyyy-mm-dd hh:mm", ValueKind.Number, "45498.5", "A number is a serial date."),
        new("Dates", "[$-411]ggge\"年\"m\"月\"d\"日\"", ValueKind.Number, "44259", "A Japanese era."),
        new("Times", "h:mm AM/PM", ValueKind.DateTime, "2024-07-25T14:30:00"),
        new("Times", "hh:mm:ss", ValueKind.Number, "0.7601", "The time is rounded to the second."),
        new("Times", "mm:ss.000", ValueKind.Number, "45498.00093"),
        new("Elapsed time", "[h]:mm:ss", ValueKind.Duration, "1.02:03:04", "Hours keep counting past 24."),
        new("Elapsed time", "[mm]:ss.00", ValueKind.Duration, "0.01:02:05.25"),
        new("Elapsed time", "[h]:mm", ValueKind.Duration, "1.5", "A number is a count of days."),
        new("General", "General", ValueKind.Number, "1234.5"),
        new("Invalid format", "[<]0", ValueKind.Number, "1234.5", "Format() returns the value as plain text."),
    ];
}

public static class ValueParser
{
    static readonly string[] DateFormats =
    [
        "yyyy-MM-dd", "yyyy-MM-ddTHH:mm", "yyyy-MM-ddTHH:mm:ss", "yyyy-MM-ddTHH:mm:ss.FFF",
        "yyyy-MM-dd HH:mm", "yyyy-MM-dd HH:mm:ss", "yyyy-MM-dd HH:mm:ss.FFF",
    ];

    public static string Hint(ValueKind kind) => kind switch
    {
        ValueKind.Number => "A number, such as 1234.5",
        ValueKind.DateTime => "A date or time, such as 2024-07-25T14:30:00",
        ValueKind.Duration => "d.hh:mm:ss, or a number of days",
        _ => "Any text",
    };

    public static bool TryParseValue(ValueKind kind, string raw, out object value, out string error)
    {
        value = raw;
        error = "";
        switch (kind)
        {
            case ValueKind.Number:
                if (double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out var d))
                {
                    value = d;
                    return true;
                }
                error = "Not a number. Use digits with a dot for decimals, such as 1234.5.";
                return false;

            case ValueKind.DateTime:
                if (DateTime.TryParseExact(raw.Trim(), DateFormats, CultureInfo.InvariantCulture, DateTimeStyles.None, out var dt))
                {
                    value = dt;
                    return true;
                }
                error = "Not a date. Use yyyy-MM-dd or yyyy-MM-ddTHH:mm:ss.";
                return false;

            case ValueKind.Duration:
                var text = raw.Trim();
                if (text.Contains(':') && TimeSpan.TryParse(text, CultureInfo.InvariantCulture, out var ts))
                {
                    value = ts;
                    return true;
                }
                if (double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var days))
                {
                    value = days;
                    return true;
                }
                error = "Not a duration. Use d.hh:mm:ss, hh:mm:ss or a number of days.";
                return false;

            default:
                return true;
        }
    }
}

public static class Snippet
{
    public static string Build(string format, object value, CultureChoice culture, bool date1904)
    {
        var culturePart = culture.Tag.Length == 0
            ? "CultureInfo.InvariantCulture"
            : $"CultureInfo.GetCultureInfo({Quote(culture.Tag)})";
        var args = $"{Literal(value)}, {culturePart}" + (date1904 ? ", isDate1904: true" : "");
        return $"using System.Globalization;\nusing ExcelNumberFormat;\n\nvar result = new NumberFormat({Quote(format)}).Format({args});";
    }

    static string Literal(object value) => value switch
    {
        double d when double.IsNaN(d) => "double.NaN",
        double d when double.IsPositiveInfinity(d) => "double.PositiveInfinity",
        double d when double.IsNegativeInfinity(d) => "double.NegativeInfinity",
        double d => Number(d),
        DateTime dt => $"new DateTime({dt.Year}, {dt.Month}, {dt.Day}, {dt.Hour}, {dt.Minute}, {dt.Second}{Millis(dt.Millisecond)})",
        TimeSpan ts => $"new TimeSpan({ts.Days}, {ts.Hours}, {ts.Minutes}, {ts.Seconds}{Millis(ts.Milliseconds)})",
        _ => Quote((string)value),
    };

    static string Number(double d)
    {
        var s = d.ToString("R", CultureInfo.InvariantCulture);
        return s.All(c => char.IsAsciiDigit(c) || c == '-') ? s + "d" : s;
    }

    static string Millis(int ms) => ms == 0 ? "" : $", {ms}";

    public static string Quote(string s)
    {
        var sb = new StringBuilder("\"");
        foreach (var c in s)
        {
            switch (c)
            {
                case '"': sb.Append("\\\""); break;
                case '\\': sb.Append("\\\\"); break;
                case '\n': sb.Append("\\n"); break;
                case '\r': sb.Append("\\r"); break;
                case '\t': sb.Append("\\t"); break;
                case < ' ': sb.Append("\\u").Append(((int)c).ToString("x4")); break;
                default: sb.Append(c); break;
            }
        }
        return sb.Append('"').ToString();
    }
}
