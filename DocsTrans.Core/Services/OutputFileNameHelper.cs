using System.Text.RegularExpressions;

namespace DocsTrans.Core.Services;

public static partial class OutputFileNameHelper
{
    private const int MaxBaseFileNameLength = 180;

    [GeneratedRegex(@"Ngày\s*(\d{1,2})\s*tháng\s*(\d{1,2})\s*năm\s*(\d{4})", RegexOptions.IgnoreCase)]
    private static partial Regex VietnameseDateRegex();

    [GeneratedRegex(@"(\d{1,2})[/.\-](\d{1,2})[/.\-](\d{4})")]
    private static partial Regex NumericDateRegex();

    [GeneratedRegex(@"\s+")]
    private static partial Regex MultiSpaceRegex();

    public static string ExtractDateForFileName(string? signatureDateText)
    {
        if (string.IsNullOrWhiteSpace(signatureDateText))
        {
            return string.Empty;
        }

        var trimmed = signatureDateText.Trim();

        var vnMatch = VietnameseDateRegex().Match(trimmed);
        if (vnMatch.Success)
        {
            return FormatDayMonthYear(vnMatch.Groups[1].Value, vnMatch.Groups[2].Value, vnMatch.Groups[3].Value);
        }

        var numMatch = NumericDateRegex().Match(trimmed);
        if (numMatch.Success)
        {
            return FormatDayMonthYear(numMatch.Groups[1].Value, numMatch.Groups[2].Value, numMatch.Groups[3].Value);
        }

        return SanitizeFileName(trimmed, allowEmpty: true);
    }

    public static string BuildDefaultBaseName(string? customerName, string? fallbackFileName, string? signatureDateText)
    {
        var basePart = !string.IsNullOrWhiteSpace(customerName)
            ? customerName.Trim()
            : Path.GetFileNameWithoutExtension(fallbackFileName ?? "CongNo");

        var datePart = ExtractDateForFileName(signatureDateText);
        var combined = string.IsNullOrWhiteSpace(datePart)
            ? basePart
            : $"{basePart} - {datePart}";

        return SanitizeFileName(combined);
    }

    public static string SanitizeFileName(string? name, bool allowEmpty = false)
    {
        if (string.IsNullOrWhiteSpace(name))
        {
            return allowEmpty ? string.Empty : "CongNo";
        }

        var invalidChars = Path.GetInvalidFileNameChars();
        var buffer = new char[name.Length];
        int idx = 0;

        foreach (var ch in name)
        {
            if (ch == '/' || ch == '\\')
            {
                buffer[idx++] = '-';
            }
            else if (!invalidChars.Contains(ch))
            {
                buffer[idx++] = ch;
            }
        }

        var cleaned = new string(buffer, 0, idx);
        cleaned = MultiSpaceRegex().Replace(cleaned, " ").Trim(' ', '.');

        if (cleaned.Length > MaxBaseFileNameLength)
        {
            cleaned = cleaned[..MaxBaseFileNameLength].TrimEnd(' ', '.');
        }

        if (string.IsNullOrWhiteSpace(cleaned))
        {
            return allowEmpty ? string.Empty : "CongNo";
        }

        return cleaned;
    }

    private static string FormatDayMonthYear(string dayStr, string monthStr, string yearStr)
    {
        var day = int.TryParse(dayStr, out var d) ? d.ToString("D2") : dayStr.PadLeft(2, '0');
        var month = int.TryParse(monthStr, out var m) ? m.ToString("D2") : monthStr.PadLeft(2, '0');
        return $"{day}-{month}-{yearStr}";
    }
}
