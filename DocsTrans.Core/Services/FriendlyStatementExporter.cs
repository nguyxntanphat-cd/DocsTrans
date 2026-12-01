using ClosedXML.Excel;
using DocsTrans.Core.Models;

namespace DocsTrans.Core.Services;

/// <summary>
/// Exports a customer-friendly, scannable debt reconciliation statement ("Bảng đối chiếu công nợ")
/// with a top KPI summary box, transaction classification, and clean running balance.
/// </summary>
public sealed class FriendlyStatementExporter
{
    private const string FontName = "Arial";
    private const string MoneyFormat = "#,##0;(#,##0);\"-\"";
    private const string SummaryMoneyFormat = "#,##0\" đ\";(#,##0)\" đ\";0\" đ\"";

    private static readonly XLColor NavyColor = XLColor.FromHtml("#1B365D");
    private static readonly XLColor SlateHeaderColor = XLColor.FromHtml("#2C4A70");
    private static readonly XLColor LightCardBg = XLColor.FromHtml("#F8FAFC");
    private static readonly XLColor HighlightCardBg = XLColor.FromHtml("#FEF3C7");
    private static readonly XLColor HighlightCardText = XLColor.FromHtml("#92400E");
    private static readonly XLColor ZebraBg = XLColor.FromHtml("#F9FAFB");
    private static readonly XLColor PaymentRowBg = XLColor.FromHtml("#ECFDF5");
    private static readonly XLColor PaymentText = XLColor.FromHtml("#065F46");
    private static readonly XLColor ReturnRowBg = XLColor.FromHtml("#FFFBEB");
    private static readonly XLColor ReturnText = XLColor.FromHtml("#92400E");
    private static readonly XLColor BorderGray = XLColor.FromHtml("#CBD5E1");
    private static readonly XLColor TotalRowBg = XLColor.FromHtml("#E2E8F0");

    public void Export(DebtStatement statement, AppSettings settings, string outputPath)
    {
        using var wb = new XLWorkbook();
        var ws = wb.Worksheets.Add("ĐỐI CHIẾU CÔNG NỢ");
        ws.ShowGridLines = false;

        ws.Style.Font.FontName = FontName;
        ws.Style.Font.FontSize = 10;

        // 9 columns: A:STT | B:Ngày | C:Số CT | D:Phân loại | E:Diễn giải | F:Giá trị đơn hàng | G:Chiết khấu/TT | H:Phát sinh ròng | I:Dư nợ lũy kế
        ws.Column(1).Width = 6.0;
        ws.Column(2).Width = 13.0;
        ws.Column(3).Width = 12.0;
        ws.Column(4).Width = 17.0;
        ws.Column(5).Width = 34.0;
        ws.Column(6).Width = 17.0;
        ws.Column(7).Width = 19.0;
        ws.Column(8).Width = 17.0;
        ws.Column(9).Width = 18.0;

        // Top Company Banner
        ws.Row(1).Height = 22;
        ws.Range("A1:I1").Merge();
        ws.Cell(1, 1).Value = settings.CompanyName;
        ws.Cell(1, 1).Style.Font.FontSize = 13;
        ws.Cell(1, 1).Style.Font.Bold = true;
        ws.Cell(1, 1).Style.Font.FontColor = NavyColor;

        ws.Row(2).Height = 18;
        ws.Range("A2:I2").Merge();
        ws.Cell(2, 1).Value = $"{settings.CompanyAddress}  |  {settings.CompanyPhone}";
        ws.Cell(2, 1).Style.Font.FontSize = 10;
        ws.Cell(2, 1).Style.Font.FontColor = XLColor.FromHtml("#475569");

        // Title Banner
        ws.Row(3).Height = 32;
        ws.Range("A3:I3").Merge();
        ws.Cell(3, 1).Value = "BẢNG ĐỐI CHIẾU CÔNG NỢ KHÁCH HÀNG";
        ws.Cell(3, 1).Style.Fill.BackgroundColor = NavyColor;
        ws.Cell(3, 1).Style.Font.FontColor = XLColor.White;
        ws.Cell(3, 1).Style.Font.FontSize = 15;
        ws.Cell(3, 1).Style.Font.Bold = true;
        ws.Cell(3, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        ws.Cell(3, 1).Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;

        // Customer Metadata Block
        ws.Row(4).Height = 20;
        ws.Range("A4:I4").Merge();
        var customerDisplay = string.IsNullOrWhiteSpace(statement.CustomerName)
            ? statement.Subtitle
            : statement.CustomerName;
        ws.Cell(4, 1).Value = $"Khách hàng: {customerDisplay}";
        ws.Cell(4, 1).Style.Font.Bold = true;
        ws.Cell(4, 1).Style.Font.FontSize = 11;
        ws.Cell(4, 1).Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;

        ws.Row(5).Height = 18;
        ws.Range("A5:E5").Merge();
        ws.Cell(5, 1).Value = $"Mã khách hàng: {statement.CustomerCode}";
        ws.Cell(5, 1).Style.Font.FontSize = 10;
        ws.Range("F5:I5").Merge();
        ws.Cell(5, 6).Value = string.IsNullOrWhiteSpace(statement.PeriodText)
            ? string.Empty
            : $"Kỳ đối chiếu: {statement.PeriodText}";
        ws.Cell(5, 6).Style.Font.FontSize = 10;
        ws.Cell(5, 6).Style.Font.Italic = true;
        ws.Cell(5, 6).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Right;

        // Calculate row indices before writing KPI cards so KPI formulas can reference the table
        const int tableHeaderRow = 10;
        const int openingRow = 11;
        int firstTxRow = 12;
        int txCount = statement.Transactions.Count;
        int lastTxRow = txCount > 0 ? firstTxRow + txCount - 1 : openingRow;
        int totalRow = lastTxRow + 1;

        // Rows 7-8: Executive KPI Summary Cards
        ws.Row(6).Height = 8;
        ws.Row(7).Height = 18;
        ws.Row(8).Height = 26;
        ws.Row(9).Height = 10;

        WriteKpiCard(ws, 7, 1, 2, "NỢ ĐẦU KỲ", $"I{openingRow}", LightCardBg, XLColor.FromHtml("#334155"));
        if (txCount > 0)
        {
            WriteKpiCard(ws, 7, 3, 5, "TỔNG MUA HÀNG (SAU CK)",
                $"SUMIF(H{firstTxRow}:H{lastTxRow},\">0\")", LightCardBg, NavyColor);
            WriteKpiCard(ws, 7, 6, 7, "ĐÃ THANH TOÁN / GIẢM TRỪ",
                $"ABS(SUMIF(H{firstTxRow}:H{lastTxRow},\"<0\"))", LightCardBg, PaymentText);
        }
        else
        {
            WriteKpiCard(ws, 7, 3, 5, "TỔNG MUA HÀNG (SAU CK)", "0", LightCardBg, NavyColor);
            WriteKpiCard(ws, 7, 6, 7, "ĐÃ THANH TOÁN / GIẢM TRỪ", "0", LightCardBg, PaymentText);
        }
        WriteKpiCard(ws, 7, 8, 9, "CÒN PHẢI THANH TOÁN", $"I{totalRow}", HighlightCardBg, HighlightCardText);

        // Table Header (Row 10)
        ws.Row(tableHeaderRow).Height = 28;
        string[] headers =
        [
            "STT", "Ngày", "Số CT", "Phân loại", "Diễn giải",
            "Giá trị đơn hàng", "Chiết khấu / Thanh toán", "Phát sinh ròng", "Dư nợ lũy kế"
        ];
        for (int c = 1; c <= headers.Length; c++)
        {
            var cell = ws.Cell(tableHeaderRow, c);
            cell.Value = headers[c - 1];
            cell.Style.Fill.BackgroundColor = SlateHeaderColor;
            cell.Style.Font.FontColor = XLColor.White;
            cell.Style.Font.Bold = true;
            cell.Style.Font.FontSize = 10;
            cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            cell.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
            cell.Style.Alignment.WrapText = true;
            cell.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
            cell.Style.Border.OutsideBorderColor = BorderGray;
        }

        // Opening Row (Row 11)
        ws.Row(openingRow).Height = 22;
        ws.Cell(openingRow, 5).Value = "Số dư đầu kỳ chuyển sang";
        ws.Cell(openingRow, 5).Style.Font.Bold = true;
        ws.Cell(openingRow, 9).Value = statement.OpeningDebit - statement.OpeningCredit;
        ws.Cell(openingRow, 9).Style.Font.Bold = true;
        ws.Cell(openingRow, 9).Style.NumberFormat.Format = MoneyFormat;
        ws.Cell(openingRow, 9).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Right;

        var openingRange = ws.Range(openingRow, 1, openingRow, 9);
        openingRange.Style.Fill.BackgroundColor = XLColor.FromHtml("#F1F5F9");
        openingRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        openingRange.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        openingRange.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
        openingRange.Style.Border.OutsideBorderColor = BorderGray;
        openingRange.Style.Border.InsideBorderColor = BorderGray;

        // Transaction Rows
        int r = firstTxRow;
        for (int i = 0; i < txCount; i++)
        {
            var tx = statement.Transactions[i];
            var (category, rowBg, badgeColor) = ClassifyTransaction(tx, i);

            ws.Row(r).Height = 22;
            ws.Cell(r, 1).Value = i + 1;
            ws.Cell(r, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

            if (tx.Date.HasValue)
            {
                ws.Cell(r, 2).Value = tx.Date.Value;
                ws.Cell(r, 2).Style.NumberFormat.Format = "dd/MM/yyyy";
            }
            ws.Cell(r, 2).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

            ws.Cell(r, 3).Value = tx.DocNumber;
            ws.Cell(r, 3).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

            ws.Cell(r, 4).Value = category;
            ws.Cell(r, 4).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Cell(r, 4).Style.Font.Bold = badgeColor != XLColor.Black;
            ws.Cell(r, 4).Style.Font.FontColor = badgeColor;

            ws.Cell(r, 5).Value = tx.Description;
            ws.Cell(r, 5).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
            ws.Cell(r, 5).Style.Alignment.WrapText = true;

            ws.Cell(r, 6).Value = tx.Debit;
            ws.Cell(r, 7).Value = tx.Credit;
            ws.Cell(r, 8).FormulaA1 = $"F{r}-G{r}";
            ws.Cell(r, 9).FormulaA1 = $"I{r - 1}+H{r}";

            for (int col = 6; col <= 9; col++)
            {
                ws.Cell(r, col).Style.NumberFormat.Format = MoneyFormat;
                ws.Cell(r, col).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Right;
            }
            ws.Cell(r, 9).Style.Font.Bold = true;

            var rowRange = ws.Range(r, 1, r, 9);
            rowRange.Style.Fill.BackgroundColor = rowBg;
            rowRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
            rowRange.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
            rowRange.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
            rowRange.Style.Border.OutsideBorderColor = BorderGray;
            rowRange.Style.Border.InsideBorderColor = BorderGray;

            r++;
        }

        // Total Row
        ws.Row(totalRow).Height = 24;
        ws.Range(totalRow, 1, totalRow, 5).Merge();
        ws.Cell(totalRow, 1).Value = "TỔNG CỘNG PHÁT SINH & DƯ NỢ CUỐI KỲ";
        ws.Cell(totalRow, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Right;

        if (txCount > 0)
        {
            ws.Cell(totalRow, 6).FormulaA1 = $"SUM(F{firstTxRow}:F{lastTxRow})";
            ws.Cell(totalRow, 7).FormulaA1 = $"SUM(G{firstTxRow}:G{lastTxRow})";
            ws.Cell(totalRow, 8).FormulaA1 = $"SUM(H{firstTxRow}:H{lastTxRow})";
        }
        else
        {
            ws.Cell(totalRow, 6).Value = 0m;
            ws.Cell(totalRow, 7).Value = 0m;
            ws.Cell(totalRow, 8).Value = 0m;
        }
        ws.Cell(totalRow, 9).FormulaA1 = $"I{lastTxRow}";

        for (int col = 6; col <= 9; col++)
        {
            ws.Cell(totalRow, col).Style.NumberFormat.Format = MoneyFormat;
            ws.Cell(totalRow, col).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Right;
        }

        var totalRange = ws.Range(totalRow, 1, totalRow, 9);
        totalRange.Style.Fill.BackgroundColor = TotalRowBg;
        totalRange.Style.Font.Bold = true;
        totalRange.Style.Font.FontSize = 10.5;
        totalRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        totalRange.Style.Border.OutsideBorder = XLBorderStyleValues.Medium;
        totalRange.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
        totalRange.Style.Border.OutsideBorderColor = NavyColor;
        totalRange.Style.Border.InsideBorderColor = BorderGray;

        // Legend & Signature Block
        int noteRow = totalRow + 2;
        ws.Row(noteRow).Height = 18;
        ws.Range(noteRow, 1, noteRow, 9).Merge();
        ws.Cell(noteRow, 1).Value = "Ghi chú: Phát sinh ròng = Giá trị đơn hàng - Chiết khấu/Thanh toán. Dư nợ lũy kế = Số dư trước + Phát sinh ròng.";
        ws.Cell(noteRow, 1).Style.Font.Italic = true;
        ws.Cell(noteRow, 1).Style.Font.FontSize = 9;
        ws.Cell(noteRow, 1).Style.Font.FontColor = XLColor.FromHtml("#64748B");

        int sigDateRow = noteRow + 1;
        int sigHeaderRow = noteRow + 2;
        int sigSubRow = noteRow + 3;

        ws.Row(sigDateRow).Height = 20;
        ws.Range(sigDateRow, 6, sigDateRow, 9).Merge();
        ws.Cell(sigDateRow, 6).Value = settings.SignatureDateText;
        ws.Cell(sigDateRow, 6).Style.Font.Italic = true;
        ws.Cell(sigDateRow, 6).Style.Font.FontSize = 11;
        ws.Cell(sigDateRow, 6).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        ws.Row(sigHeaderRow).Height = 22;
        ws.Range(sigHeaderRow, 2, sigHeaderRow, 4).Merge();
        ws.Cell(sigHeaderRow, 2).Value = "XÁC NHẬN CỦA KHÁCH HÀNG";
        ws.Cell(sigHeaderRow, 2).Style.Font.Bold = true;
        ws.Cell(sigHeaderRow, 2).Style.Font.FontSize = 11;
        ws.Cell(sigHeaderRow, 2).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        ws.Range(sigHeaderRow, 6, sigHeaderRow, 9).Merge();
        ws.Cell(sigHeaderRow, 6).Value = "ĐẠI DIỆN CÔNG TY / NHÂN VIÊN";
        ws.Cell(sigHeaderRow, 6).Style.Font.Bold = true;
        ws.Cell(sigHeaderRow, 6).Style.Font.FontSize = 11;
        ws.Cell(sigHeaderRow, 6).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        ws.Row(sigSubRow).Height = 18;
        ws.Range(sigSubRow, 2, sigSubRow, 4).Merge();
        ws.Cell(sigSubRow, 2).Value = "(Ký, ghi rõ họ tên)";
        ws.Cell(sigSubRow, 2).Style.Font.Italic = true;
        ws.Cell(sigSubRow, 2).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        ws.Range(sigSubRow, 6, sigSubRow, 9).Merge();
        ws.Cell(sigSubRow, 6).Value = "(Ký, ghi rõ họ tên)";
        ws.Cell(sigSubRow, 6).Style.Font.Italic = true;
        ws.Cell(sigSubRow, 6).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        // Print Setup
        ws.PageSetup.PaperSize = XLPaperSize.A4Paper;
        ws.PageSetup.PageOrientation = XLPageOrientation.Portrait;
        ws.PageSetup.FitToPages(1, 0);
        ws.PageSetup.Margins.Left = 0.3937;
        ws.PageSetup.Margins.Right = 0.3937;
        ws.PageSetup.Margins.Top = 0.3937;
        ws.PageSetup.Margins.Bottom = 0.3937;

        wb.SaveAs(outputPath);
    }

    private static void WriteKpiCard(
        IXLWorksheet ws, int topRow, int colStart, int colEnd,
        string label, string formula, XLColor bgColor, XLColor valueColor)
    {
        var labelRange = ws.Range(topRow, colStart, topRow, colEnd);
        labelRange.Merge();
        labelRange.Value = label;
        labelRange.Style.Fill.BackgroundColor = bgColor;
        labelRange.Style.Font.FontSize = 9;
        labelRange.Style.Font.Bold = true;
        labelRange.Style.Font.FontColor = XLColor.FromHtml("#475569");
        labelRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        labelRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;

        var valueRange = ws.Range(topRow + 1, colStart, topRow + 1, colEnd);
        valueRange.Merge();
        var cell = ws.Cell(topRow + 1, colStart);
        if (formula == "0")
        {
            cell.Value = 0m;
        }
        else
        {
            cell.FormulaA1 = formula;
        }
        valueRange.Style.Fill.BackgroundColor = bgColor;
        valueRange.Style.Font.FontSize = 12.5;
        valueRange.Style.Font.Bold = true;
        valueRange.Style.Font.FontColor = valueColor;
        valueRange.Style.NumberFormat.Format = SummaryMoneyFormat;
        valueRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        valueRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;

        var cardRange = ws.Range(topRow, colStart, topRow + 1, colEnd);
        cardRange.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        cardRange.Style.Border.OutsideBorderColor = BorderGray;
    }

    public static (string Category, XLColor RowBg, XLColor TextColor) ClassifyTransaction(TransactionRow tx, int index)
    {
        if (tx.Debit == 0 && tx.Credit > 0 ||
            tx.DocNumber.StartsWith("PT", StringComparison.OrdinalIgnoreCase) ||
            tx.DocNumber.StartsWith("NTTK", StringComparison.OrdinalIgnoreCase))
        {
            return ("Thanh toán", PaymentRowBg, PaymentText);
        }

        if (tx.Credit > tx.Debit ||
            tx.DocNumber.StartsWith("btl", StringComparison.OrdinalIgnoreCase) ||
            tx.DocNumber.StartsWith("TL", StringComparison.OrdinalIgnoreCase))
        {
            return ("Đổi / Trả hàng", ReturnRowBg, ReturnText);
        }

        var bg = index % 2 == 1 ? ZebraBg : XLColor.White;
        if (tx.Debit > 0 && tx.Credit > 0)
        {
            return ("Mua hàng (có CK)", bg, NavyColor);
        }

        return ("Mua hàng", bg, XLColor.FromHtml("#1E293B"));
    }
}
