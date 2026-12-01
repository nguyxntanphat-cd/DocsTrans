using ClosedXML.Excel;
using DocsTrans.Core.Models;
using DocsTrans.Core.Services;

namespace DocsTrans.Tests;

public class StatementConversionTests : IDisposable
{
    private readonly string _samplePath;

    public StatementConversionTests()
    {
        _samplePath = Path.Combine(Path.GetTempPath(), $"DocsTrans_Sample_{Guid.NewGuid():N}.xlsx");
        CreateSampleOriginalWorkbook(_samplePath);
    }

    public void Dispose()
    {
        if (File.Exists(_samplePath))
        {
            File.Delete(_samplePath);
        }
    }

    private static void CreateSampleOriginalWorkbook(string path)
    {
        using var wb = new XLWorkbook();
        var ws = wb.Worksheets.Add("CHI TIẾT CÔNG NỢ PHẢI THU KHÁC");

        ws.Cell("A1").Value = "CHI TIẾT CÔNG NỢ PHẢI THU KHÁCH HÀNG";
        ws.Cell("A2").Value = "Khách hàng: MK VĨNH THÀNH - TDP 6 - 267 TRẦN QUÝ CÁP - P. NINH HIỆP - KHÁNH HÒA, Tài khoản: 131, Loại tiền: <<Tổng hợp>>, Tháng 10 năm 2026";

        ws.Cell("A4").Value = "Mã khách hàng";
        ws.Cell("B4").Value = "Ngày chứng từ";
        ws.Cell("C4").Value = "Số chứng từ";
        ws.Cell("D4").Value = "Diễn giải";
        ws.Cell("E4").Value = "Phát sinh";
        ws.Cell("G4").Value = "Số dư";
        ws.Cell("E5").Value = "Nợ";
        ws.Cell("F5").Value = "Có";
        ws.Cell("G5").Value = "Nợ";
        ws.Cell("H5").Value = "Có";

        ws.Cell("A6").Value = "Tên khách hàng: MK VĨNH THÀNH - TDP 6 - 267 TRẦN QUÝ CÁP - P. NINH HIỆP - KHÁNH HÒA";
        ws.Cell("E6").Value = 35875000m;
        ws.Cell("F6").Value = 32405000m;

        ws.Cell("A7").Value = "MTR-00056";
        ws.Cell("D7").Value = "Số dư đầu kỳ";
        ws.Cell("G7").Value = 5590000m;
        ws.Cell("H7").Value = 0m;

        void AddRow(int r, DateTime dt, string doc, string desc, decimal debit, decimal credit, decimal balD, decimal balC)
        {
            ws.Cell(r, 1).Value = "MTR-00056";
            ws.Cell(r, 2).Value = dt;
            ws.Cell(r, 3).Value = doc;
            ws.Cell(r, 4).Value = desc;
            ws.Cell(r, 5).Value = debit;
            ws.Cell(r, 6).Value = credit;
            ws.Cell(r, 7).Value = balD;
            ws.Cell(r, 8).Value = balC;
        }

        AddRow(8, new DateTime(2026, 10, 1), "BH22144", "ĐƠN 156 HC: MUA 1 TẶNG 1", 2500000m, 0m, 8090000m, 0m);
        AddRow(9, new DateTime(2026, 10, 19), "BH23861", "Đổi 23 miếng HC lấy lại + 2.00", 287500m, 0m, 8377500m, 0m);
        AddRow(10, new DateTime(2026, 10, 19), "BH23863", "GỌNG KO HỘP (-80%)", 32800000m, 0m, 41177500m, 0m);
        AddRow(11, new DateTime(2026, 10, 19), "BH23863", "GỌNG KO HỘP (-80%)", 0m, 26240000m, 14937500m, 0m);
        AddRow(12, new DateTime(2026, 10, 19), "PT02873", "a tú thu tiền mặt ", 0m, 5590000m, 9347500m, 0m);
        AddRow(13, new DateTime(2026, 10, 31), "btl684", "KH đổi 23m 156HC", 0m, 575000m, 8772500m, 0m);
        AddRow(14, new DateTime(2026, 10, 31), "btl684", "KH đổi 23m 156HC", 287500m, 0m, 9060000m, 0m);

        ws.Cell("A15").Value = "MTR-00056";
        ws.Cell("D15").Value = "Cộng";
        ws.Cell("E15").Value = 35875000m;
        ws.Cell("F15").Value = 32405000m;
        ws.Cell("G15").Value = 9060000m;
        ws.Cell("H15").Value = 0m;

        ws.Cell("A16").Value = "Tổng cộng";
        ws.Cell("E16").Value = 35875000m;
        ws.Cell("F16").Value = 32405000m;

        wb.SaveAs(path);
    }

    [Fact]
    public void Reader_MergesConsecutiveDuplicateDocNumbers_FromOriginalSample()
    {
        var reader = new OriginalExcelReader();
        var statement = reader.Read(_samplePath);

        Assert.Equal("MTR-00056", statement.CustomerCode);
        Assert.Equal(5590000m, statement.OpeningDebit);
        Assert.Equal(0m, statement.OpeningCredit);
        Assert.Equal(7, statement.RawTransactionCount);
        Assert.Equal(5, statement.Transactions.Count);

        // Verify BH23863 merged (32,800,000 debit + 26,240,000 credit)
        var bh23863 = statement.Transactions[2];
        Assert.Equal("BH23863", bh23863.DocNumber);
        Assert.Equal(32800000m, bh23863.Debit);
        Assert.Equal(26240000m, bh23863.Credit);
        Assert.Equal(14937500m, bh23863.BalanceDebit);

        // Verify btl684 merged (287,500 debit + 575,000 credit)
        var btl684 = statement.Transactions[4];
        Assert.Equal("btl684", btl684.DocNumber);
        Assert.Equal(287500m, btl684.Debit);
        Assert.Equal(575000m, btl684.Credit);
        Assert.Equal(9060000m, btl684.BalanceDebit);
    }

    [Fact]
    public void StandardAimExporter_ProducesExpectedLayoutFormulasAndSignature()
    {
        var reader = new OriginalExcelReader();
        var statement = reader.Read(_samplePath);

        var settings = new AppSettings
        {
            SignatureDateText = "Ngày 24 tháng 11 năm 2026"
        };

        var tempFile = Path.Combine(Path.GetTempPath(), $"DocsTrans_AimTest_{Guid.NewGuid():N}.xlsx");
        try
        {
            var exporter = new StandardAimExporter();
            exporter.Export(statement, settings, tempFile);

            using var wb = new XLWorkbook(tempFile);
            var ws = wb.Worksheets.First();

            Assert.Equal("CÔNG TY TNHH SAVI OPTIC", ws.Cell("A1").GetString());
            Assert.Equal("CHI TIẾT CÔNG NỢ PHẢI THU KHÁCH HÀNG", ws.Cell("A4").GetString());
            Assert.Equal(
                "Khách hàng: MK VĨNH THÀNH - TDP 6 - 267 TRẦN QUÝ CÁP - P. NINH HIỆP - KHÁNH HÒA, Tháng 10 năm 2026",
                ws.Cell("A5").GetString());
            Assert.False(ws.ShowGridLines);

            // Column widths: B=11.86 and E..I equal at 13.3
            Assert.Equal(11.86, ws.Column(2).Width, 2);
            for (int col = 5; col <= 9; col++)
            {
                Assert.Equal(13.3, ws.Column(col).Width, 2);
            }

            Assert.Equal("Giá trị đơn hàng", ws.Cell("E8").GetString());
            Assert.Equal("Chiết khấu/ Thanh toán", ws.Cell("F8").GetString());
            Assert.Equal("Thành tiền", ws.Cell("G8").GetString());

            // Opening balance
            Assert.Equal("Số dư đầu kỳ", ws.Cell("D9").GetString());
            Assert.Equal(5590000m, (decimal)ws.Cell("H9").GetDouble());

            // Formulas on rows 10..14
            Assert.Equal("E10-F10", ws.Cell("G10").FormulaA1);
            Assert.Equal("IF(H9 - I9 + G10 > 0, H9 - I9 + G10, 0)", ws.Cell("H10").FormulaA1);
            Assert.Equal("IF(I9 - H9 - G10 > 0, I9 - H9 - G10, 0)", ws.Cell("I10").FormulaA1);
            Assert.Equal("E12-F12", ws.Cell("G12").FormulaA1);
            Assert.Equal("IF(H13 - I13 + G14 > 0, H13 - I13 + G14, 0)", ws.Cell("H14").FormulaA1);
            Assert.Equal("IF(I13 - H13 - G14 > 0, I13 - H13 - G14, 0)", ws.Cell("I14").FormulaA1);

            // Row 13 (DocNumber "PT02873") should have yellow fill + red font on columns D..G
            for (int col = 4; col <= 7; col++)
            {
                Assert.Equal(XLColor.FromHtml("#FFFF00"), ws.Cell(13, col).Style.Fill.BackgroundColor);
                Assert.Equal(XLColor.FromHtml("#FF0000"), ws.Cell(13, col).Style.Font.FontColor);
            }
            // Non-PT/NTTK row (row 10, "BH22144") should not be yellow
            Assert.NotEqual(XLColor.FromHtml("#FFFF00"), ws.Cell(10, 4).Style.Fill.BackgroundColor);

            // Verify PTxxx and NTTKxxx detection helper directly
            Assert.True(StandardAimExporter.IsPaymentCollectionRow("PT01113"));
            Assert.True(StandardAimExporter.IsPaymentCollectionRow("nttk0045"));
            Assert.True(StandardAimExporter.IsPaymentCollectionRow("NTTK"));
            Assert.False(StandardAimExporter.IsPaymentCollectionRow("BH22144"));
            Assert.False(StandardAimExporter.IsPaymentCollectionRow("btl684"));

            // Totals on row 15
            Assert.Equal("Cộng", ws.Cell("D15").GetString());
            Assert.Equal("SUM(E10:E14)", ws.Cell("E15").FormulaA1);
            Assert.Equal("SUM(F10:F14)", ws.Cell("F15").FormulaA1);
            Assert.Equal("SUM(G10:G14)", ws.Cell("G15").FormulaA1);
            Assert.Equal("H14", ws.Cell("H15").FormulaA1);

            // Signature block on rows 16..18 (E:I and B:C, 14pt, heights 23.25 / 16.5 / 16.5)
            Assert.Equal("Ngày 24 tháng 11 năm 2026", ws.Cell("E16").GetString());
            Assert.Equal("Khách hàng", ws.Cell("B17").GetString());
            Assert.Equal("Nhân viên", ws.Cell("E17").GetString());
            Assert.Equal("(Ký, họ tên)", ws.Cell("B18").GetString());
            Assert.Equal("(Ký, họ tên)", ws.Cell("E18").GetString());
            Assert.Equal(23.25, ws.Row(16).Height, 2);
            Assert.Equal(16.5, ws.Row(17).Height, 2);
            Assert.Equal(16.5, ws.Row(18).Height, 2);
            Assert.Equal(14, ws.Cell("E16").Style.Font.FontSize);
            Assert.Equal(14, ws.Cell("B17").Style.Font.FontSize);
            Assert.Equal(14, ws.Cell("E17").Style.Font.FontSize);
            Assert.Equal(14, ws.Cell("B18").Style.Font.FontSize);
            Assert.Equal(14, ws.Cell("E18").Style.Font.FontSize);
            Assert.Contains(ws.MergedRanges, r => r.RangeAddress.ToStringRelative() == "E16:I16");
            Assert.Contains(ws.MergedRanges, r => r.RangeAddress.ToStringRelative() == "E17:I17");
            Assert.Contains(ws.MergedRanges, r => r.RangeAddress.ToStringRelative() == "E18:I18");
        }
        finally
        {
            if (File.Exists(tempFile)) File.Delete(tempFile);
        }
    }

    [Fact]
    public void FriendlyStatementExporter_ProducesKpiSummaryClassificationsAndSignature()
    {
        var reader = new OriginalExcelReader();
        var statement = reader.Read(_samplePath);

        var settings = new AppSettings
        {
            SignatureDateText = "Ngày 24 tháng 11 năm 2026"
        };

        var tempFile = Path.Combine(Path.GetTempPath(), $"DocsTrans_FriendlyTest_{Guid.NewGuid():N}.xlsx");
        try
        {
            var exporter = new FriendlyStatementExporter();
            exporter.Export(statement, settings, tempFile);

            using var wb = new XLWorkbook(tempFile);
            var ws = wb.Worksheets.First();

            Assert.Equal("BẢNG ĐỐI CHIẾU CÔNG NỢ KHÁCH HÀNG", ws.Cell("A3").GetString());
            Assert.Equal("NỢ ĐẦU KỲ", ws.Cell("A7").GetString());
            Assert.Equal("CÒN PHẢI THANH TOÁN", ws.Cell("H7").GetString());
            Assert.Equal("I11", ws.Cell("A8").FormulaA1);
            Assert.Equal("I17", ws.Cell("H8").FormulaA1);

            // Classifications for the 5 merged rows (rows 12..16)
            Assert.Equal("Mua hàng", ws.Cell("D12").GetString());
            Assert.Equal("Mua hàng (có CK)", ws.Cell("D14").GetString());
            Assert.Equal("Thanh toán", ws.Cell("D15").GetString());
            Assert.Equal("Đổi / Trả hàng", ws.Cell("D16").GetString());

            // Running balance formula & totals
            Assert.Equal("F12-G12", ws.Cell("H12").FormulaA1);
            Assert.Equal("I11+H12", ws.Cell("I12").FormulaA1);
            Assert.Equal("SUM(F12:F16)", ws.Cell("F17").FormulaA1);
            Assert.Equal("I16", ws.Cell("I17").FormulaA1);

            // Signature date
            Assert.Equal("Ngày 24 tháng 11 năm 2026", ws.Cell("F20").GetString());
            Assert.Equal("XÁC NHẬN CỦA KHÁCH HÀNG", ws.Cell("B21").GetString());
            Assert.Equal("ĐẠI DIỆN CÔNG TY / NHÂN VIÊN", ws.Cell("F21").GetString());
        }
        finally
        {
            if (File.Exists(tempFile)) File.Delete(tempFile);
        }
    }

    [Fact]
    public void SettingsStore_PersistsSignatureDateAndCompanyInfo()
    {
        var tempConfig = Path.Combine(Path.GetTempPath(), $"DocsTrans_Settings_{Guid.NewGuid():N}", "settings.json");
        try
        {
            var store = new SettingsStore(tempConfig);
            var original = new AppSettings
            {
                SignatureDateText = "Ngày 30 tháng 11 năm 2026",
                SelectedFormat = ExportFormat.Both,
                OpenAfterConvert = false
            };

            store.Save(original);
            var reloaded = store.Load();

            Assert.Equal("Ngày 30 tháng 11 năm 2026", reloaded.SignatureDateText);
            Assert.Equal(ExportFormat.Both, reloaded.SelectedFormat);
            Assert.False(reloaded.OpenAfterConvert);
        }
        finally
        {
            var dir = Path.GetDirectoryName(tempConfig);
            if (!string.IsNullOrWhiteSpace(dir) && Directory.Exists(dir))
            {
                Directory.Delete(dir, recursive: true);
            }
        }
    }

    [Fact]
    public void DocumentConverter_ExportsBothFormatsCleanly()
    {
        var tempDir = Path.Combine(Path.GetTempPath(), $"DocsTrans_Out_{Guid.NewGuid():N}");
        try
        {
            var converter = new DocumentConverter();
            var settings = new AppSettings
            {
                SelectedFormat = ExportFormat.Both,
                SignatureDateText = "Ngày 19 tháng 11 năm 2026"
            };

            var result = converter.ConvertFile(_samplePath, settings, tempDir);

            Assert.Equal(7, result.RawRowCount);
            Assert.Equal(5, result.MergedRowCount);
            Assert.Equal(2, result.OutputFiles.Count);
            Assert.All(result.OutputFiles, path => Assert.True(File.Exists(path)));
            Assert.Equal(
                "MK VĨNH THÀNH - TDP 6 - 267 TRẦN QUÝ CÁP - P. NINH HIỆP - KHÁNH HÒA - 19-11-2026.xlsx",
                Path.GetFileName(result.OutputFiles[0]));
            Assert.Equal(
                "MK VĨNH THÀNH - TDP 6 - 267 TRẦN QUÝ CÁP - P. NINH HIỆP - KHÁNH HÒA - 19-11-2026 - ThanThien.xlsx",
                Path.GetFileName(result.OutputFiles[1]));
        }
        finally
        {
            if (Directory.Exists(tempDir))
            {
                Directory.Delete(tempDir, recursive: true);
            }
        }
    }

    [Fact]
    public void OutputFileNameHelper_BuildsCustomerAddressAndDate_AndSanitizesSlashes()
    {
        var defaultName = OutputFileNameHelper.BuildDefaultBaseName(
            "MK VĨNH THÀNH - TDP 6 - 267 TRẦN QUÝ CÁP - P. NINH HIỆP - KHÁNH HÒA",
            @"D:\DocsTrans\Original.xlsx",
            "Ngày 19 tháng 11 năm 2026");

        Assert.Equal(
            "MK VĨNH THÀNH - TDP 6 - 267 TRẦN QUÝ CÁP - P. NINH HIỆP - KHÁNH HÒA - 19-11-2026",
            defaultName);

        var sanitized = OutputFileNameHelper.BuildDefaultBaseName(
            "KHÁCH A - 10/20 Kỳ Đồng",
            @"D:\DocsTrans\Original.xlsx",
            "05/12/2026");

        Assert.Equal("KHÁCH A - 10-20 Kỳ Đồng - 05-12-2026", sanitized);
    }

    [Fact]
    public void DocumentConverter_RespectsCustomBaseFileName()
    {
        var tempDir = Path.Combine(Path.GetTempPath(), $"DocsTrans_Custom_{Guid.NewGuid():N}");
        try
        {
            var converter = new DocumentConverter();
            var settings = new AppSettings
            {
                SelectedFormat = ExportFormat.StandardAim,
                SignatureDateText = "Ngày 19 tháng 11 năm 2026"
            };

            var result = converter.ConvertFile(
                _samplePath,
                settings,
                tempDir,
                "CongNo_VinhThanh_Thang10");

            Assert.Single(result.OutputFiles);
            Assert.Equal("CongNo_VinhThanh_Thang10.xlsx", Path.GetFileName(result.OutputFiles[0]));
            Assert.True(File.Exists(result.OutputFiles[0]));
        }
        finally
        {
            if (Directory.Exists(tempDir))
            {
                Directory.Delete(tempDir, recursive: true);
            }
        }
    }

    [Theory]
    [InlineData("v1.0.2", 1, 0, 1, true)]
    [InlineData("v1.1.0", 1, 0, 1, true)]
    [InlineData("2.0.0", 1, 0, 1, true)]
    [InlineData("v1.0.1", 1, 0, 1, false)]
    [InlineData("v1.0.0", 1, 0, 1, false)]
    [InlineData("invalid", 1, 0, 1, false)]
    [InlineData(null, 1, 0, 1, false)]
    public void AppUpdateService_IsNewerVersion_ComparesSemVerCorrectly(
        string? tag, int major, int minor, int build, bool expected)
    {
        var current = new Version(major, minor, build);
        Assert.Equal(expected, AppUpdateService.IsNewerVersion(tag, current));
    }

    [Fact]
    public void GenericSaleDescription_DetectionAndOverride_WorksEndToEnd()
    {
        Assert.True(OriginalExcelReader.IsGenericSaleDescription("Đơn hàng bán cho MK 39 - 167 Đ. N4 - BIÊN HÒA"));
        Assert.True(OriginalExcelReader.IsGenericSaleDescription("Bán hàng MK 39 - 167 Đ. N4 - BIÊN HÒA"));
        Assert.False(OriginalExcelReader.IsGenericSaleDescription("GỌNG KO HỘP (-70%)"));

        // Verify CleanSubtitle preserves "Từ ngày ... đến ngày ..."
        Assert.Equal(
            "Khách hàng: MK 39 - 167 Đ. N4 - BIÊN HÒA, Từ ngày 11/10/2026 đến ngày 30/11/2026",
            StandardAimExporter.CleanSubtitle(
                "Khách hàng: MK 39 - 167 Đ. N4 - BIÊN HÒA, Tài khoản: 131, Loại tiền: <<Tổng hợp>>, Từ ngày 11/10/2026 đến ngày 30/11/2026"));

        var tempDir = Path.Combine(Path.GetTempPath(), $"DocsTrans_DescOverride_{Guid.NewGuid():N}");
        try
        {
            var converter = new DocumentConverter();
            var settings = new AppSettings
            {
                SelectedFormat = ExportFormat.StandardAim,
                SignatureDateText = "Ngày 30 tháng 11 năm 2026"
            };
            var overrides = new Dictionary<int, string>
            {
                [0] = "TRÒNG 156 HC - THAY THẾ"
            };

            var result = converter.ConvertFile(_samplePath, settings, tempDir, "OverrideTest", overrides);
            using var wb = new XLWorkbook(result.OutputFiles[0]);
            var ws = wb.Worksheets.First();

            Assert.Equal("TRÒNG 156 HC - THAY THẾ", ws.Cell("D10").GetString());
        }
        finally
        {
            if (Directory.Exists(tempDir))
            {
                Directory.Delete(tempDir, recursive: true);
            }
        }
    }
}
