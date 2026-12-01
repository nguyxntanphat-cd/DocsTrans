using System.Text.RegularExpressions;
using ClosedXML.Excel;
using DocsTrans.Core.Models;

namespace DocsTrans.Core.Services;

public sealed partial class StandardAimExporter
{
    private const string FontName = "Times New Roman";
    private const string MoneyFormat = "#,##0;(#,##0);";
    private const string TotalMoneyFormat = "#,##0;(#,##0);0";

    [GeneratedRegex(@",?\s*Tài khoản:\s*.*?(?=,|;|Loại tiền:|Từ ngày|Tháng|$)", RegexOptions.IgnoreCase)]
    private static partial Regex AccountPartRegex();

    [GeneratedRegex(@",?\s*Loại tiền:\s*.*?(?=,|;|Từ ngày|Tháng|$)", RegexOptions.IgnoreCase)]
    private static partial Regex CurrencyPartRegex();

    [GeneratedRegex(@"\s*[,;]\s*[,;]+\s*")]
    private static partial Regex DuplicateCommaRegex();

    public void Export(DebtStatement statement, AppSettings settings, string outputPath)
    {
        using var wb = new XLWorkbook();
        var sheetName = SanitizeSheetName(statement.SheetName);
        var ws = wb.Worksheets.Add(sheetName);
        ws.ShowGridLines = false;

        ws.Style.Font.FontName = FontName;
        ws.Style.Font.FontSize = 12;

        // Column widths matching MK 39 reference file (B=11.86, E..I equal at 13.3)
        ws.Column(1).Width = 13.15;
        ws.Column(2).Width = 11.86;
        ws.Column(3).Width = 12.86;
        ws.Column(4).Width = 32.71;
        ws.Column(5).Width = 13.3;
        ws.Column(6).Width = 13.3;
        ws.Column(7).Width = 13.3;
        ws.Column(8).Width = 13.3;
        ws.Column(9).Width = 13.3;

        // Rows 1-3: Company Header
        ws.Row(1).Height = 20.25;
        ws.Cell(1, 1).Value = settings.CompanyName;
        ws.Cell(1, 1).Style.Font.FontSize = 14;
        ws.Cell(1, 1).Style.Font.Bold = true;
        ws.Cell(1, 1).Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;

        ws.Row(2).Height = 20.25;
        ws.Cell(2, 1).Value = settings.CompanyAddress;
        ws.Cell(2, 1).Style.Font.FontSize = 14;
        ws.Cell(2, 1).Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;

        ws.Row(3).Height = 20.25;
        ws.Range("A3:C3").Merge();
        ws.Cell(3, 1).Value = settings.CompanyPhone;
        ws.Cell(3, 1).Style.Font.FontSize = 14;
        ws.Cell(3, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
        ws.Cell(3, 1).Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        ws.Cell(3, 1).Style.Alignment.WrapText = true;

        // Row 4: Title
        ws.Row(4).Height = 28.35;
        ws.Range("A4:I4").Merge();
        ws.Cell(4, 1).Value = statement.Title;
        ws.Cell(4, 1).Style.Font.FontSize = 20;
        ws.Cell(4, 1).Style.Font.Bold = true;
        ws.Cell(4, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        ws.Cell(4, 1).Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        ws.Cell(4, 1).Style.Alignment.WrapText = true;

        // Rows 5-6: Subtitle (strip "Tài khoản: ..., Loại tiền: ...", ensure enough height so date range never clips)
        var cleanedSubtitle = CleanSubtitle(statement.Subtitle);
        ws.Row(5).Height = 28.35;
        ws.Row(6).Height = cleanedSubtitle.Length > 110 ? 36.0
            : cleanedSubtitle.Length > 80 ? 26.0
            : 15.0;
        ws.Range("A5:I6").Merge();
        ws.Cell(5, 1).Value = cleanedSubtitle;
        ws.Cell(5, 1).Style.Font.FontSize = 16;
        ws.Cell(5, 1).Style.Font.Bold = true;
        ws.Cell(5, 1).Style.Font.Italic = true;
        ws.Cell(5, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        ws.Cell(5, 1).Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        ws.Cell(5, 1).Style.Alignment.WrapText = true;

        // Rows 7-8: Table Headers
        ws.Row(7).Height = 21.75;
        ws.Row(8).Height = 31.5;

        ws.Range("A7:A8").Merge().Value = "Mã khách hàng";
        ws.Range("B7:B8").Merge().Value = "Ngày chứng từ";
        ws.Range("C7:C8").Merge().Value = "Số chứng từ";
        ws.Range("D7:D8").Merge().Value = "Diễn giải";
        ws.Range("E7:G7").Merge().Value = "Phát sinh";
        ws.Cell("E8").Value = "Giá trị đơn hàng";
        ws.Cell("F8").Value = "Chiết khấu/ Thanh toán";
        ws.Cell("G8").Value = "Thành tiền";
        ws.Range("H7:I7").Merge().Value = "Số dư";
        ws.Cell("H8").Value = "Nợ";
        ws.Cell("I8").Value = "Có";

        var headerRange = ws.Range("A7:I8");
        headerRange.Style.Font.FontSize = 12;
        headerRange.Style.Font.Bold = true;
        headerRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        headerRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        headerRange.Style.Alignment.WrapText = true;
        headerRange.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        headerRange.Style.Border.InsideBorder = XLBorderStyleValues.Thin;

        // Row 9: Opening balance
        const int openingRow = 9;
        ws.Row(openingRow).Height = 15.75;
        ws.Cell(openingRow, 1).Value = statement.CustomerCode;
        ws.Cell(openingRow, 4).Value = "Số dư đầu kỳ";
        ws.Cell(openingRow, 5).Value = 0m;
        ws.Cell(openingRow, 6).Value = 0m;
        ws.Cell(openingRow, 8).Value = statement.OpeningDebit;
        ws.Cell(openingRow, 9).Value = statement.OpeningCredit;

        var openingRange = ws.Range(openingRow, 1, openingRow, 9);
        openingRange.Style.Font.FontSize = 12;
        openingRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        openingRange.Style.Alignment.WrapText = true;
        openingRange.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        openingRange.Style.Border.InsideBorder = XLBorderStyleValues.Thin;

        ws.Cell(openingRow, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
        ws.Cell(openingRow, 2).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        ws.Cell(openingRow, 3).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
        ws.Cell(openingRow, 4).Style.Font.Bold = true;
        ws.Cell(openingRow, 4).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
        ws.Cell(openingRow, 8).Style.Font.Bold = true;

        for (int col = 5; col <= 9; col++)
        {
            ws.Cell(openingRow, col).Style.NumberFormat.Format = MoneyFormat;
            ws.Cell(openingRow, col).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Right;
        }

        // Transaction rows
        int firstDataRow = 10;
        int currentRow = firstDataRow;

        foreach (var tx in statement.Transactions)
        {
            if (tx.Description.Length > 32 || tx.Description.Contains('\n'))
            {
                ws.Row(currentRow).Height = 31.5;
            }

            ws.Cell(currentRow, 1).Value = tx.CustomerCode;
            if (tx.Date.HasValue)
            {
                ws.Cell(currentRow, 2).Value = tx.Date.Value;
                ws.Cell(currentRow, 2).Style.NumberFormat.Format = "dd/MM/yyyy";
            }
            ws.Cell(currentRow, 3).Value = tx.DocNumber;
            ws.Cell(currentRow, 4).Value = tx.Description;

            ws.Cell(currentRow, 5).Value = tx.Debit;
            ws.Cell(currentRow, 6).Value = tx.Credit;
            ws.Cell(currentRow, 7).FormulaA1 = $"E{currentRow}-F{currentRow}";

            int prevRow = currentRow - 1;
            ws.Cell(currentRow, 8).FormulaA1 = $"IF(H{prevRow} - I{prevRow} + G{currentRow} > 0, H{prevRow} - I{prevRow} + G{currentRow}, 0)";
            ws.Cell(currentRow, 9).FormulaA1 = $"IF(I{prevRow} - H{prevRow} - G{currentRow} > 0, I{prevRow} - H{prevRow} - G{currentRow}, 0)";

            var rowRange = ws.Range(currentRow, 1, currentRow, 9);
            rowRange.Style.Font.FontSize = 12;
            rowRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
            rowRange.Style.Alignment.WrapText = true;
            rowRange.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
            rowRange.Style.Border.InsideBorder = XLBorderStyleValues.Thin;

            ws.Cell(currentRow, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
            ws.Cell(currentRow, 2).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Cell(currentRow, 3).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
            ws.Cell(currentRow, 4).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;

            for (int col = 5; col <= 9; col++)
            {
                ws.Cell(currentRow, col).Style.NumberFormat.Format = MoneyFormat;
                ws.Cell(currentRow, col).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Right;
            }

            if (IsPaymentCollectionRow(tx.DocNumber))
            {
                var highlightRange = ws.Range(currentRow, 4, currentRow, 7);
                highlightRange.Style.Fill.BackgroundColor = XLColor.FromHtml("#FFFF00");
                highlightRange.Style.Font.FontColor = XLColor.FromHtml("#FF0000");
            }

            currentRow++;
        }

        // Total row ("Cộng")
        int totalRow = currentRow;
        int lastDataRow = currentRow - 1;
        ws.Row(totalRow).Height = 18.0;

        ws.Cell(totalRow, 1).Value = statement.CustomerCode;
        ws.Cell(totalRow, 4).Value = "Cộng";

        if (statement.Transactions.Count > 0)
        {
            ws.Cell(totalRow, 5).FormulaA1 = $"SUM(E{firstDataRow}:E{lastDataRow})";
            ws.Cell(totalRow, 6).FormulaA1 = $"SUM(F{firstDataRow}:F{lastDataRow})";
            ws.Cell(totalRow, 7).FormulaA1 = $"SUM(G{firstDataRow}:G{lastDataRow})";
            ws.Cell(totalRow, 8).FormulaA1 = $"H{lastDataRow}";
            ws.Cell(totalRow, 9).FormulaA1 = $"I{lastDataRow}";
        }
        else
        {
            ws.Cell(totalRow, 5).Value = 0m;
            ws.Cell(totalRow, 6).Value = 0m;
            ws.Cell(totalRow, 7).Value = 0m;
            ws.Cell(totalRow, 8).FormulaA1 = $"H{openingRow}";
            ws.Cell(totalRow, 9).FormulaA1 = $"I{openingRow}";
        }

        var totalRange = ws.Range(totalRow, 1, totalRow, 9);
        totalRange.Style.Font.FontSize = 12;
        totalRange.Style.Font.Bold = true;
        totalRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        totalRange.Style.Alignment.WrapText = true;
        totalRange.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        totalRange.Style.Border.InsideBorder = XLBorderStyleValues.Thin;

        ws.Cell(totalRow, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
        ws.Cell(totalRow, 2).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        ws.Cell(totalRow, 3).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
        ws.Cell(totalRow, 4).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;

        for (int col = 5; col <= 9; col++)
        {
            ws.Cell(totalRow, col).Style.NumberFormat.Format = col >= 8 ? MoneyFormat : TotalMoneyFormat;
            ws.Cell(totalRow, col).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Right;
        }

        // Signature section (matching MK 39 rows 19-21: E:I and B:C, 14pt, ht 23.25 / 16.5 / 16.5)
        int sigDateRow = totalRow + 1;
        int sigTitleRow = totalRow + 2;
        int sigNoteRow = totalRow + 3;

        ws.Row(sigDateRow).Height = 23.25;
        ws.Range(sigDateRow, 5, sigDateRow, 9).Merge();
        ws.Cell(sigDateRow, 5).Value = settings.SignatureDateText;
        ws.Cell(sigDateRow, 5).Style.Font.FontSize = 14;
        ws.Cell(sigDateRow, 5).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        ws.Cell(sigDateRow, 5).Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;

        ws.Row(sigTitleRow).Height = 16.5;
        ws.Range(sigTitleRow, 2, sigTitleRow, 3).Merge();
        ws.Cell(sigTitleRow, 2).Value = "Khách hàng";
        ws.Cell(sigTitleRow, 2).Style.Font.FontSize = 14;
        ws.Cell(sigTitleRow, 2).Style.Font.Bold = true;
        ws.Cell(sigTitleRow, 2).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        ws.Cell(sigTitleRow, 2).Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;

        ws.Range(sigTitleRow, 5, sigTitleRow, 9).Merge();
        ws.Cell(sigTitleRow, 5).Value = "Nhân viên";
        ws.Cell(sigTitleRow, 5).Style.Font.FontSize = 14;
        ws.Cell(sigTitleRow, 5).Style.Font.Bold = true;
        ws.Cell(sigTitleRow, 5).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        ws.Cell(sigTitleRow, 5).Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;

        ws.Row(sigNoteRow).Height = 16.5;
        ws.Range(sigNoteRow, 2, sigNoteRow, 3).Merge();
        ws.Cell(sigNoteRow, 2).Value = "(Ký, họ tên)";
        ws.Cell(sigNoteRow, 2).Style.Font.FontSize = 14;
        ws.Cell(sigNoteRow, 2).Style.Font.Italic = true;
        ws.Cell(sigNoteRow, 2).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        ws.Cell(sigNoteRow, 2).Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;

        ws.Range(sigNoteRow, 5, sigNoteRow, 9).Merge();
        ws.Cell(sigNoteRow, 5).Value = "(Ký, họ tên)";
        ws.Cell(sigNoteRow, 5).Style.Font.FontSize = 14;
        ws.Cell(sigNoteRow, 5).Style.Font.Italic = true;
        ws.Cell(sigNoteRow, 5).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        ws.Cell(sigNoteRow, 5).Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;

        // Print & Page Setup
        ws.PageSetup.PaperSize = XLPaperSize.A4Paper;
        ws.PageSetup.PageOrientation = XLPageOrientation.Portrait;
        ws.PageSetup.FitToPages(1, 0);
        ws.PageSetup.Margins.Left = 0.3937;
        ws.PageSetup.Margins.Right = 0.3937;
        ws.PageSetup.Margins.Top = 0.3937;
        ws.PageSetup.Margins.Bottom = 0.3937;
        ws.PageSetup.Margins.Header = 0.5;
        ws.PageSetup.Margins.Footer = 0.5;

        wb.SaveAs(outputPath);
    }

    public static string CleanSubtitle(string? subtitle)
    {
        if (string.IsNullOrWhiteSpace(subtitle))
        {
            return string.Empty;
        }

        var cleaned = AccountPartRegex().Replace(subtitle, string.Empty);
        cleaned = CurrencyPartRegex().Replace(cleaned, string.Empty);
        cleaned = DuplicateCommaRegex().Replace(cleaned, ", ");
        return cleaned.Trim().Trim(',').Trim();
    }

    public static bool IsPaymentCollectionRow(string? docNumber)
    {
        if (string.IsNullOrWhiteSpace(docNumber))
        {
            return false;
        }

        var code = docNumber.Trim();
        return code.StartsWith("PT", StringComparison.OrdinalIgnoreCase) ||
               code.StartsWith("NTTK", StringComparison.OrdinalIgnoreCase);
    }

    internal static string SanitizeSheetName(string name)
    {
        if (string.IsNullOrWhiteSpace(name))
        {
            return "CHI TIẾT CÔNG NỢ";
        }

        char[] invalid = ['\\', '/', '?', '*', '[', ']', ':'];
        var cleaned = new string(name.Where(c => !invalid.Contains(c)).ToArray()).Trim();
        if (cleaned.Length > 31)
        {
            cleaned = cleaned[..31];
        }
        return string.IsNullOrWhiteSpace(cleaned) ? "CHI TIẾT CÔNG NỢ" : cleaned;
    }
}
