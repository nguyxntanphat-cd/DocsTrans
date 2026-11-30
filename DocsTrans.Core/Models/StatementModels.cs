namespace DocsTrans.Core.Models;

public enum ExportFormat
{
    StandardAim = 0,
    CustomerFriendly = 1,
    Both = 2
}

public sealed class TransactionRow
{
    public string CustomerCode { get; set; } = string.Empty;
    public DateTime? Date { get; set; }
    public string DocNumber { get; set; } = string.Empty;
    public string Description { get; set; } = string.Empty;
    public decimal Debit { get; set; }
    public decimal Credit { get; set; }
    public decimal BalanceDebit { get; set; }
    public decimal BalanceCredit { get; set; }
}

public sealed class DebtStatement
{
    public string SheetName { get; set; } = "CHI TIẾT CÔNG NỢ PHẢI THU KHÁC";
    public string Title { get; set; } = "CHI TIẾT CÔNG NỢ PHẢI THU KHÁCH HÀNG";
    public string Subtitle { get; set; } = string.Empty;
    public string CustomerName { get; set; } = string.Empty;
    public string CustomerCode { get; set; } = string.Empty;
    public string PeriodText { get; set; } = string.Empty;
    public decimal OpeningDebit { get; set; }
    public decimal OpeningCredit { get; set; }
    public List<TransactionRow> Transactions { get; set; } = new();
    public decimal OriginalTotalDebit { get; set; }
    public decimal OriginalTotalCredit { get; set; }
    public decimal OriginalClosingDebit { get; set; }
    public decimal OriginalClosingCredit { get; set; }
    public int RawTransactionCount { get; set; }
}

public sealed class AppSettings
{
    public string SignatureDateText { get; set; } = FormatVietnameseDate(DateTime.Today);
    public string CompanyName { get; set; } = "CÔNG TY TNHH SAVI OPTIC";
    public string CompanyAddress { get; set; } = "Địa chỉ: 10/20 Kỳ Đồng, Phường Nhiêu Lộc, Thành phố Hồ Chí Minh, Việt Nam";
    public string CompanyPhone { get; set; } = "Số điện thoại: 0967643335";
    public ExportFormat SelectedFormat { get; set; } = ExportFormat.StandardAim;
    public bool OpenAfterConvert { get; set; } = true;
    public string? LastOutputFolder { get; set; }

    public static string FormatVietnameseDate(DateTime date)
        => $"Ngày {date:dd} tháng {date:MM} năm {date:yyyy}";
}

public sealed record ConversionResult(
    string SourceFile,
    IReadOnlyList<string> OutputFiles,
    int RawRowCount,
    int MergedRowCount
);
