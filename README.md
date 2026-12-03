# DocsTrans

Ứng dụng Windows nhẹ (.NET 10 WPF) hỗ trợ chuyển đổi file Excel **Chi tiết công nợ phải thu khách hàng** từ định dạng xuất kế toán sang biểu mẫu đối chiếu công nợ chuẩn in ấn và biểu mẫu thân thiện dễ đọc cho khách hàng.

## Tính năng chính

- **Tự động gộp chứng từ trùng liên tiếp**: Các dòng liên tiếp có cùng **Số chứng từ** được gộp thành 1 dòng (cộng dồn cột `Nợ` thành **Giá trị đơn hàng**, cột `Có` thành **Chiết khấu/ Thanh toán**).
- **Công thức Excel động**:
  - Cột **Thành tiền**: `=E{r}-F{r}`
  - Cột **Số dư Nợ**: `=IF(H{r-1} - I{r-1} + G{r} > 0, H{r-1} - I{r-1} + G{r}, 0)`
  - Cột **Số dư Có**: `=IF(I{r-1} - H{r-1} - G{r} > 0, I{r-1} - H{r-1} - G{r}, 0)`
  - Dòng **Cộng**: tự động tính `SUM` và liên kết số dư cuối kỳ.
- **Tự động tô chữ đỏ dòng thanh toán**: Các dòng có **Số chứng từ** bắt đầu bằng `PT` (`PTxxx`) hoặc `NTTK` được tô chữ đỏ (không tô nền vàng) trên các cột diễn giải & phát sinh (`D:G`).
- **2 tùy chọn định dạng xuất**:
  1. **Mẫu chuẩn**: Giữ nguyên bố cục bảng công nợ, header thông tin công ty, cột `Thành tiền` và vùng ký tên **Khách hàng** / **Nhân viên**.
  2. **Mẫu thân thiện khách hàng**: Bổ sung 4 thẻ tóm tắt KPI đầu trang (*Nợ đầu kỳ*, *Tổng mua hàng sau CK*, *Đã thanh toán / Giảm trừ*, *Còn phải thanh toán*) và phân loại màu theo từng giao dịch (*Mua hàng*, *Thanh toán*, *Đổi / Trả hàng*).
  3. Hỗ trợ **xuất cả 2 mẫu cùng lúc**.
- **Đặt tên file thông minh & sửa trực tiếp**: Tự động đặt tên theo `Tên khách hàng - Địa chỉ - dd-MM-yyyy` và cho phép chỉnh sửa tên file ngay trước khi chuyển đổi.
- **Quét & thay thế diễn giải tự động**: Tự động lọc và gộp nhóm các dòng chứa `"Đơn hàng bán cho"` / `"Bán hàng"` để thay thế đồng loạt trước khi xuất file.
- **Tự động rút gọn tiêu đề phụ & tắt Gridlines**: Loại bỏ `Tài khoản: ..., Loại tiền: ...` khỏi dòng thông tin khách hàng (giữ trọn khoảng thời gian) và mặc định tắt Gridlines khi xem/in.
- **Lưu cache ngày ký & thông tin công ty**: Tự động lưu ngày ký tên và header công ty vào `%LocalAppData%\DocsTrans\settings.json` cho các lần sử dụng sau.
- **Tự động cập nhật từ xa (GitHub Releases)**: Khi mở app (hoặc bấm **Kiểm tra cập nhật**), app tự kiểm tra phiên bản mới nhất trên GitHub Releases, tải về và tự khởi động lại.
- **Kéo thả nhiều file cùng lúc**: Chạy hoàn toàn độc lập, không cần mở sẵn Microsoft Excel.

## Tải về & Sử dụng (Windows 10/11 64-bit)

1. Vào mục [**Releases**](https://github.com/nguyxntanphat-cd/DocsTrans/releases) và tải file `DocsTrans.exe` của bản mới nhất (`v1.0.4`).
2. Mở trực tiếp `DocsTrans.exe` — **không cần cài đặt .NET hay thư viện bổ sung**.
3. Kéo thả file `.xlsx` gốc vào ứng dụng, kiểm tra ngày ký / tên file xuất và bấm **Chuyển đổi ngay**.

## Cấu trúc dự án

```text
DocsTrans/
├── DocsTrans.slnx          # Solution file (.NET 10)
├── DocsTrans.Core/         # Thư viện đọc Excel, gộp dữ liệu, xuất mẫu & lưu cấu hình (ClosedXML)
├── DocsTrans.App/          # Ứng dụng giao diện Windows (WPF)
└── DocsTrans.Tests/        # Bộ kiểm thử đơn vị (xUnit)
```

## Build & Kiểm thử từ mã nguồn

Yêu cầu: [.NET 10 SDK](https://dotnet.microsoft.com/download/dotnet/10.0) trên Windows.

```powershell
# Chạy unit tests
dotnet test DocsTrans.slnx

# Build bản Release
dotnet build DocsTrans.App\DocsTrans.App.csproj -c Release

# Đóng gói 1 file .exe độc lập (không cần cài .NET trên máy đích)
dotnet publish DocsTrans.App\DocsTrans.App.csproj -c Release -r win-x64 `
  --self-contained true -p:PublishSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true `
  -o Publish
```
