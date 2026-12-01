using System.Globalization;
using System.Text.RegularExpressions;
using ClosedXML.Excel;
using DocsTrans.Core.Models;

namespace DocsTrans.Core.Services;

public sealed class OriginalExcelReader
{
    private static readonly CultureInfo ViCulture = new("vi-VN");

    public static bool IsGenericSaleDescription(string? description)
        => !string.IsNullOrWhiteSpace(description) &&
           (description.Contains("Đơn hàng bán cho", StringComparison.OrdinalIgnoreCase) ||
            description.Contains("Bán hàng", StringComparison.OrdinalIgnoreCase));

    public string ReadCustomerName(string filePath)
    {
        if (!File.Exists(filePath))
        {
            return string.Empty;
        }

        using var stream = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var workbook = new XLWorkbook(stream);
        var ws = workbook.Worksheets.FirstOrDefault();
        if (ws is null)
        {
            return string.Empty;
        }

        var subtitle = ws.Cell(2, 1).GetString().Trim();
        var (customerName, _) = ParseSubtitle(subtitle);
        if (!string.IsNullOrWhiteSpace(customerName))
        {
            return customerName;
        }

        int maxScan = Math.Min(12, ws.LastRowUsed()?.RowNumber() ?? 12);
        for (int r = 4; r <= maxScan; r++)
        {
            var colA = GetCellText(ws.Cell(r, 1));
            if (colA.StartsWith("Tên khách hàng:", StringComparison.OrdinalIgnoreCase))
            {
                return colA["Tên khách hàng:".Length..].Trim();
            }
        }

        return string.Empty;
    }

    public DebtStatement Read(string filePath)
    {
        if (!File.Exists(filePath))
        {
            throw new FileNotFoundException("Không tìm thấy file nguồn.", filePath);
        }

        using var stream = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var workbook = new XLWorkbook(stream);
        var ws = workbook.Worksheets.FirstOrDefault()
            ?? throw new InvalidDataException("File Excel không có sheet dữ liệu nào.");

        var headerRow = FindHeaderRow(ws);
        var title = ws.Cell(1, 1).GetString().Trim();
        var subtitleParts = new List<string>();
        for (int r = 2; r < headerRow; r++)
        {
            var part = ws.Cell(r, 1).GetString().Trim();
            if (!string.IsNullOrWhiteSpace(part))
            {
                subtitleParts.Add(part);
            }
        }
        var subtitle = string.Join(", ", subtitleParts);

        var (customerName, periodText) = ParseSubtitle(subtitle);

        var lastRow = ws.LastRowUsed()?.RowNumber() ?? headerRow;

        var statement = new DebtStatement
        {
            SheetName = string.IsNullOrWhiteSpace(ws.Name) ? "CHI TIẾT CÔNG NỢ PHẢI THU KHÁC" : ws.Name,
            Title = string.IsNullOrWhiteSpace(title) ? "CHI TIẾT CÔNG NỢ PHẢI THU KHÁCH HÀNG" : title,
            Subtitle = subtitle,
            CustomerName = customerName,
            PeriodText = periodText
        };

        var rawTransactions = new List<TransactionRow>();

        for (int r = headerRow + 1; r <= lastRow; r++)
        {
            var colA = GetCellText(ws.Cell(r, 1));
            var colC = GetCellText(ws.Cell(r, 3));
            var colD = GetCellText(ws.Cell(r, 4));
            var colE = GetCellText(ws.Cell(r, 5));

            // Skip subheader row ("Nợ" / "Có")
            if (r == headerRow + 1 &&
                (colE.Equals("Nợ", StringComparison.OrdinalIgnoreCase) ||
                 GetCellText(ws.Cell(r, 6)).Equals("Có", StringComparison.OrdinalIgnoreCase)))
            {
                continue;
            }

            // Skip customer group header row ("Tên khách hàng: ...")
            if (colA.StartsWith("Tên khách hàng:", StringComparison.OrdinalIgnoreCase))
            {
                if (string.IsNullOrWhiteSpace(statement.CustomerName))
                {
                    statement.CustomerName = colA["Tên khách hàng:".Length..].Trim();
                }
                continue;
            }

            // Stop at grand total row
            if (colA.Equals("Tổng cộng", StringComparison.OrdinalIgnoreCase))
            {
                if (statement.OriginalTotalDebit == 0 && statement.OriginalTotalCredit == 0)
                {
                    statement.OriginalTotalDebit = GetDecimal(ws.Cell(r, 5));
                    statement.OriginalTotalCredit = GetDecimal(ws.Cell(r, 6));
                }
                break;
            }

            // Customer subtotal row ("Cộng")
            if (colD.Equals("Cộng", StringComparison.OrdinalIgnoreCase))
            {
                statement.OriginalTotalDebit = GetDecimal(ws.Cell(r, 5));
                statement.OriginalTotalCredit = GetDecimal(ws.Cell(r, 6));
                statement.OriginalClosingDebit = GetDecimal(ws.Cell(r, 7));
                statement.OriginalClosingCredit = GetDecimal(ws.Cell(r, 8));
                continue;
            }

            // Opening balance row ("Số dư đầu kỳ")
            if (colD.Equals("Số dư đầu kỳ", StringComparison.OrdinalIgnoreCase))
            {
                if (!string.IsNullOrWhiteSpace(colA))
                {
                    statement.CustomerCode = colA;
                }
                statement.OpeningDebit = GetDecimal(ws.Cell(r, 7));
                statement.OpeningCredit = GetDecimal(ws.Cell(r, 8));
                continue;
            }

            // Skip completely empty rows
            if (string.IsNullOrWhiteSpace(colA) &&
                string.IsNullOrWhiteSpace(colC) &&
                string.IsNullOrWhiteSpace(colD) &&
                ws.Cell(r, 5).IsEmpty() &&
                ws.Cell(r, 6).IsEmpty())
            {
                continue;
            }

            if (string.IsNullOrWhiteSpace(statement.CustomerCode) && !string.IsNullOrWhiteSpace(colA))
            {
                statement.CustomerCode = colA;
            }

            rawTransactions.Add(new TransactionRow
            {
                CustomerCode = string.IsNullOrWhiteSpace(colA) ? statement.CustomerCode : colA,
                Date = GetDate(ws.Cell(r, 2)),
                DocNumber = colC,
                Description = ws.Cell(r, 4).GetString().TrimEnd('\r', '\n'),
                Debit = GetDecimal(ws.Cell(r, 5)),
                Credit = GetDecimal(ws.Cell(r, 6)),
                BalanceDebit = GetDecimal(ws.Cell(r, 7)),
                BalanceCredit = GetDecimal(ws.Cell(r, 8))
            });
        }

        statement.RawTransactionCount = rawTransactions.Count;
        statement.Transactions = MergeConsecutiveDuplicates(rawTransactions);
        return statement;
    }

    public static List<TransactionRow> MergeConsecutiveDuplicates(IEnumerable<TransactionRow> rows)
    {
        var merged = new List<TransactionRow>();

        foreach (var row in rows)
        {
            if (merged.Count > 0 &&
                !string.IsNullOrWhiteSpace(row.DocNumber) &&
                string.Equals(merged[^1].DocNumber.Trim(), row.DocNumber.Trim(), StringComparison.OrdinalIgnoreCase))
            {
                var prev = merged[^1];
                prev.Debit += row.Debit;
                prev.Credit += row.Credit;
                prev.BalanceDebit = row.BalanceDebit;
                prev.BalanceCredit = row.BalanceCredit;

                if (!string.IsNullOrWhiteSpace(row.Description) &&
                    !prev.Description.Contains(row.Description.Trim(), StringComparison.OrdinalIgnoreCase))
                {
                    prev.Description = string.IsNullOrWhiteSpace(prev.Description)
                        ? row.Description.Trim()
                        : $"{prev.Description} / {row.Description.Trim()}";
                }
            }
            else
            {
                merged.Add(new TransactionRow
                {
                    CustomerCode = row.CustomerCode,
                    Date = row.Date,
                    DocNumber = row.DocNumber.Trim(),
                    Description = row.Description,
                    Debit = row.Debit,
                    Credit = row.Credit,
                    BalanceDebit = row.BalanceDebit,
                    BalanceCredit = row.BalanceCredit
                });
            }
        }

        return merged;
    }

    private static int FindHeaderRow(IXLWorksheet ws)
    {
        int maxScan = Math.Min(20, ws.LastRowUsed()?.RowNumber() ?? 10);
        for (int r = 1; r <= maxScan; r++)
        {
            var c3 = GetCellText(ws.Cell(r, 3));
            if (c3.Equals("Số chứng từ", StringComparison.OrdinalIgnoreCase))
            {
                return r;
            }
        }
        return 4;
    }

    private static (string CustomerName, string PeriodText) ParseSubtitle(string subtitle)
    {
        if (string.IsNullOrWhiteSpace(subtitle))
        {
            return (string.Empty, string.Empty);
        }

        string customerName = string.Empty;
        var match = Regex.Match(subtitle, @"Khách hàng:\s*(.+?)(?=,\s*Tài khoản:|$)", RegexOptions.IgnoreCase);
        if (match.Success)
        {
            customerName = match.Groups[1].Value.Trim();
        }

        string periodText = string.Empty;
        int lastComma = subtitle.LastIndexOf(',');
        if (lastComma >= 0 && lastComma < subtitle.Length - 1)
        {
            periodText = subtitle[(lastComma + 1)..].Trim();
        }

        return (customerName, periodText);
    }

    private static string GetCellText(IXLCell cell)
        => cell.IsEmpty() ? string.Empty : cell.GetString().Trim();

    private static DateTime? GetDate(IXLCell cell)
    {
        if (cell.IsEmpty())
        {
            return null;
        }

        if (cell.DataType == XLDataType.DateTime)
        {
            return cell.GetDateTime();
        }

        if (cell.DataType == XLDataType.Number)
        {
            var serial = cell.GetDouble();
            if (serial > 1)
            {
                return DateTime.FromOADate(serial);
            }
        }

        var text = cell.GetString().Trim();
        if (string.IsNullOrWhiteSpace(text))
        {
            return null;
        }

        if (double.TryParse(text, NumberStyles.Any, CultureInfo.InvariantCulture, out var numSerial) && numSerial > 1000)
        {
            return DateTime.FromOADate(numSerial);
        }

        string[] formats = ["dd/MM/yyyy", "d/M/yyyy", "dd-MM-yyyy", "yyyy-MM-dd"];
        if (DateTime.TryParseExact(text, formats, ViCulture, DateTimeStyles.None, out var parsed) ||
            DateTime.TryParse(text, ViCulture, DateTimeStyles.None, out parsed))
        {
            return parsed;
        }

        return null;
    }

    private static decimal GetDecimal(IXLCell cell)
    {
        if (cell.IsEmpty())
        {
            return 0m;
        }

        if (cell.DataType == XLDataType.Number)
        {
            return Convert.ToDecimal(cell.GetDouble());
        }

        var text = cell.GetString().Trim();
        if (string.IsNullOrWhiteSpace(text))
        {
            return 0m;
        }

        if (decimal.TryParse(text, NumberStyles.Any, CultureInfo.InvariantCulture, out var inv))
        {
            return inv;
        }

        if (decimal.TryParse(text, NumberStyles.Any, ViCulture, out var vi))
        {
            return vi;
        }

        return 0m;
    }
}
