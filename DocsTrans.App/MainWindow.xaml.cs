using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using DocsTrans.Core.Models;
using DocsTrans.Core.Services;
using Microsoft.Win32;

namespace DocsTrans.App;

public sealed class FileItem : INotifyPropertyChanged
{
    private string _outputBaseName = string.Empty;

    public required string SourcePath { get; init; }
    public string SourceFileName => Path.GetFileName(SourcePath);
    public string CustomerName { get; init; } = string.Empty;
    public bool IsManuallyEdited { get; set; }

    public string OutputBaseName
    {
        get => _outputBaseName;
        set
        {
            if (_outputBaseName != value)
            {
                _outputBaseName = value;
                OnPropertyChanged();
            }
        }
    }

    public event PropertyChangedEventHandler? PropertyChanged;

    private void OnPropertyChanged([CallerMemberName] string? name = null)
        => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(name));
}

public sealed class DescriptionOverrideItem : INotifyPropertyChanged
{
    private string _newDescription = string.Empty;
    private bool _isSelected = true;

    public required string SourcePath { get; init; }
    public string SourceFileName => Path.GetFileName(SourcePath);
    public List<int> TransactionIndices { get; init; } = new();
    public List<string> DocNumbers { get; init; } = new();
    public string OriginalDescription { get; init; } = string.Empty;

    public string GroupBadge => $"({TransactionIndices.Count} dòng)";
    public string DocsTooltip => $"{SourceFileName}\nSố CT: {string.Join(", ", DocNumbers)}";

    public bool IsSelected
    {
        get => _isSelected;
        set
        {
            if (_isSelected != value)
            {
                _isSelected = value;
                OnPropertyChanged();
            }
        }
    }

    public string NewDescription
    {
        get => _newDescription;
        set
        {
            if (_newDescription != value)
            {
                _newDescription = value;
                OnPropertyChanged();
            }
        }
    }

    public event PropertyChangedEventHandler? PropertyChanged;

    private void OnPropertyChanged([CallerMemberName] string? name = null)
        => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(name));
}

public partial class MainWindow : Window
{
    private readonly SettingsStore _settingsStore = new();
    private readonly OriginalExcelReader _reader = new();
    private readonly DocumentConverter _converter = new();
    private readonly AppUpdateService _updateService = new();
    private readonly ObservableCollection<FileItem> _selectedFiles = new();
    private readonly ObservableCollection<DescriptionOverrideItem> _matchedDescriptions = new();
    private AppSettings _settings;
    private bool _isInitializing = true;
    private string? _lastGeneratedFolder;

    public MainWindow()
    {
        InitializeComponent();
        LstFiles.ItemsSource = _selectedFiles;
        LstMatchedDescriptions.ItemsSource = _matchedDescriptions;
        _settings = _settingsStore.Load();
        ApplySettingsToUi();
        TxtVersion.Text = $"v{GetCurrentVersionText()}";
        _isInitializing = false;
        Loaded += MainWindow_Loaded;
    }

    private async void MainWindow_Loaded(object sender, RoutedEventArgs e)
    {
        await CheckForUpdatesAsync(isManual: false);
    }

    private async void BtnCheckUpdate_Click(object sender, RoutedEventArgs e)
    {
        await CheckForUpdatesAsync(isManual: true);
    }

    private async Task CheckForUpdatesAsync(bool isManual)
    {
        try
        {
            if (isManual)
            {
                BtnCheckUpdate.IsEnabled = false;
                SetStatus("Đang kiểm tra bản cập nhật mới trên GitHub...");
            }

            var currentVersion = GetCurrentVersion();
            var update = await _updateService.CheckForUpdateAsync(currentVersion);

            if (update is null)
            {
                if (isManual)
                {
                    SetStatus($"Bạn đang dùng phiên bản mới nhất (v{GetCurrentVersionText()}).");
                    MessageBox.Show(
                        $"Bạn đang sử dụng phiên bản mới nhất (v{GetCurrentVersionText()}).",
                        "Không có bản cập nhật mới",
                        MessageBoxButton.OK,
                        MessageBoxImage.Information);
                }
                return;
            }

            var answer = MessageBox.Show(
                $"Đã có phiên bản mới {update.LatestVersionTag} (hiện tại: v{GetCurrentVersionText()}).\n\nBạn có muốn tải về và cập nhật tự động ngay bây giờ không?",
                "Có bản cập nhật mới",
                MessageBoxButton.YesNo,
                MessageBoxImage.Question);

            if (answer != MessageBoxResult.Yes)
            {
                if (isManual)
                {
                    SetStatus($"Đã bỏ qua bản cập nhật {update.LatestVersionTag}.");
                }
                return;
            }

            var currentExePath = Environment.ProcessPath;
            if (string.IsNullOrWhiteSpace(currentExePath) ||
                !currentExePath.EndsWith(".exe", StringComparison.OrdinalIgnoreCase))
            {
                MessageBox.Show(
                    "Không xác định được đường dẫn file thực thi để tự cập nhật.",
                    "Không thể cập nhật",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
                return;
            }

            BtnCheckUpdate.IsEnabled = false;
            BtnConvert.IsEnabled = false;
            var progress = new Progress<int>(pct => SetStatus($"Đang tải bản cập nhật {update.LatestVersionTag}... {pct}%"));

            await _updateService.DownloadAndApplyUpdateAsync(update.DownloadUrl, currentExePath, progress);
            SetStatus("Tải xong! Đang khởi động lại ứng dụng để áp dụng bản mới...");
            Application.Current.Shutdown();
        }
        catch (Exception ex)
        {
            if (isManual)
            {
                SetStatus("Không thể kiểm tra cập nhật.");
                MessageBox.Show(
                    $"Không thể kiểm tra hoặc tải bản cập nhật:\n{ex.Message}",
                    "Lỗi cập nhật",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
            }
        }
        finally
        {
            BtnCheckUpdate.IsEnabled = true;
            BtnConvert.IsEnabled = true;
        }
    }

    private static Version GetCurrentVersion()
        => Assembly.GetExecutingAssembly().GetName().Version ?? new Version(1, 0, 1);

    private static string GetCurrentVersionText()
    {
        var v = GetCurrentVersion();
        return $"{v.Major}.{v.Minor}.{Math.Max(0, v.Build)}";
    }

    private void ApplySettingsToUi()
    {
        TxtSignatureDate.Text = _settings.SignatureDateText;
        TxtCompanyName.Text = _settings.CompanyName;
        TxtCompanyAddress.Text = _settings.CompanyAddress;
        TxtCompanyPhone.Text = _settings.CompanyPhone;
        TxtOutputFolder.Text = _settings.LastOutputFolder ?? string.Empty;
        ChkOpenAfterConvert.IsChecked = _settings.OpenAfterConvert;

        switch (_settings.SelectedFormat)
        {
            case ExportFormat.CustomerFriendly:
                RbFriendly.IsChecked = true;
                break;
            case ExportFormat.Both:
                RbBoth.IsChecked = true;
                break;
            default:
                RbStandard.IsChecked = true;
                break;
        }
    }

    private void SaveSettingsFromUi()
    {
        if (_isInitializing) return;

        _settings.SignatureDateText = TxtSignatureDate.Text.Trim();
        _settings.CompanyName = TxtCompanyName.Text.Trim();
        _settings.CompanyAddress = TxtCompanyAddress.Text.Trim();
        _settings.CompanyPhone = TxtCompanyPhone.Text.Trim();
        _settings.LastOutputFolder = string.IsNullOrWhiteSpace(TxtOutputFolder.Text) ? null : TxtOutputFolder.Text.Trim();
        _settings.OpenAfterConvert = ChkOpenAfterConvert.IsChecked == true;

        if (RbFriendly.IsChecked == true)
            _settings.SelectedFormat = ExportFormat.CustomerFriendly;
        else if (RbBoth.IsChecked == true)
            _settings.SelectedFormat = ExportFormat.Both;
        else
            _settings.SelectedFormat = ExportFormat.StandardAim;

        _settingsStore.Save(_settings);
    }

    private void AddFiles(IEnumerable<string> paths)
    {
        int added = 0;
        var currentDateText = TxtSignatureDate.Text;

        foreach (var path in paths)
        {
            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path)) continue;
            var ext = Path.GetExtension(path);
            if (!ext.Equals(".xlsx", StringComparison.OrdinalIgnoreCase)) continue;

            if (_selectedFiles.Any(f => string.Equals(f.SourcePath, path, StringComparison.OrdinalIgnoreCase)))
                continue;

            string customerName = string.Empty;
            try
            {
                var statement = _reader.Read(path);
                customerName = statement.CustomerName;

                var groupedMatches = new Dictionary<string, DescriptionOverrideItem>(StringComparer.OrdinalIgnoreCase);

                for (int i = 0; i < statement.Transactions.Count; i++)
                {
                    var tx = statement.Transactions[i];
                    if (OriginalExcelReader.IsGenericSaleDescription(tx.Description))
                    {
                        var key = tx.Description.Trim();
                        if (!groupedMatches.TryGetValue(key, out var group))
                        {
                            group = new DescriptionOverrideItem
                            {
                                SourcePath = path,
                                OriginalDescription = tx.Description,
                                NewDescription = tx.Description,
                                IsSelected = true
                            };
                            groupedMatches[key] = group;
                            _matchedDescriptions.Add(group);
                        }

                        group.TransactionIndices.Add(i);
                        if (!string.IsNullOrWhiteSpace(tx.DocNumber))
                        {
                            group.DocNumbers.Add(tx.DocNumber);
                        }
                    }
                }
            }
            catch
            {
                // Fallback to file stem if preview metadata fails to read
            }

            var defaultBaseName = OutputFileNameHelper.BuildDefaultBaseName(customerName, path, currentDateText);

            _selectedFiles.Add(new FileItem
            {
                SourcePath = path,
                CustomerName = customerName,
                OutputBaseName = defaultBaseName,
                IsManuallyEdited = false
            });
            added++;
        }

        UpdateFileListVisibility();
        UpdateDescriptionReplaceCard();
        if (added > 0)
        {
            int totalMatchedRows = _matchedDescriptions.Sum(g => g.TransactionIndices.Count);
            var matchedNote = totalMatchedRows > 0
                ? $" Phát hiện {totalMatchedRows} dòng ({_matchedDescriptions.Count} nhóm) diễn giải cần kiểm tra/thay thế."
                : string.Empty;
            SetStatus($"Đã thêm {added} file. Tổng cộng {_selectedFiles.Count} file sẵn sàng chuyển đổi.{matchedNote}");
        }
    }

    private void RefreshDefaultOutputNames()
    {
        if (_isInitializing) return;

        var currentDateText = TxtSignatureDate.Text;
        foreach (var item in _selectedFiles)
        {
            if (!item.IsManuallyEdited)
            {
                item.OutputBaseName = OutputFileNameHelper.BuildDefaultBaseName(
                    item.CustomerName,
                    item.SourcePath,
                    currentDateText);
            }
        }
    }

    private void UpdateFileListVisibility()
    {
        bool hasFiles = _selectedFiles.Count > 0;
        LstFiles.Visibility = hasFiles ? Visibility.Visible : Visibility.Collapsed;
        EmptyHint.Visibility = hasFiles ? Visibility.Collapsed : Visibility.Visible;
    }

    private void UpdateDescriptionReplaceCard()
    {
        bool hasMatches = _matchedDescriptions.Count > 0;
        DescriptionReplaceCard.Visibility = hasMatches ? Visibility.Visible : Visibility.Collapsed;
        if (hasMatches)
        {
            int totalRows = _matchedDescriptions.Sum(g => g.TransactionIndices.Count);
            TxtMatchedCount.Text = $"Phát hiện {totalRows} dòng ({_matchedDescriptions.Count} nhóm trùng) có \"Đơn hàng bán cho\" / \"Bán hàng\"";
        }
    }

    private void BtnPickFiles_Click(object sender, RoutedEventArgs e)
    {
        var dialog = new OpenFileDialog
        {
            Title = "Chọn file công nợ Excel gốc (.xlsx)",
            Filter = "Excel Workbook (*.xlsx)|*.xlsx",
            Multiselect = true
        };

        if (dialog.ShowDialog() == true)
        {
            AddFiles(dialog.FileNames);
        }
    }

    private void BtnClearFiles_Click(object sender, RoutedEventArgs e)
    {
        _selectedFiles.Clear();
        _matchedDescriptions.Clear();
        UpdateFileListVisibility();
        UpdateDescriptionReplaceCard();
        SetStatus("Đã xóa danh sách file.");
    }

    private void BtnRemoveFile_Click(object sender, RoutedEventArgs e)
    {
        if (sender is Button btn && btn.Tag is FileItem item)
        {
            _selectedFiles.Remove(item);
            for (int i = _matchedDescriptions.Count - 1; i >= 0; i--)
            {
                if (string.Equals(_matchedDescriptions[i].SourcePath, item.SourcePath, StringComparison.OrdinalIgnoreCase))
                {
                    _matchedDescriptions.RemoveAt(i);
                }
            }
            UpdateFileListVisibility();
            UpdateDescriptionReplaceCard();
            SetStatus($"Đã xóa \"{item.SourceFileName}\". Còn {_selectedFiles.Count} file.");
        }
    }

    private void BtnApplyReplace_Click(object sender, RoutedEventArgs e)
    {
        var replacement = TxtReplaceText.Text;
        int replacedGroups = 0;
        int replacedRows = 0;

        foreach (var item in _matchedDescriptions)
        {
            if (item.IsSelected)
            {
                item.NewDescription = replacement;
                replacedGroups++;
                replacedRows += item.TransactionIndices.Count;
            }
        }

        SetStatus($"Đã thay thế diễn giải cho {replacedGroups} nhóm ({replacedRows} dòng) thành: \"{replacement}\"");
    }

    private void BtnResetDescriptions_Click(object sender, RoutedEventArgs e)
    {
        foreach (var item in _matchedDescriptions)
        {
            item.NewDescription = item.OriginalDescription;
        }
        SetStatus("Đã khôi phục toàn bộ diễn giải về nội dung gốc.");
    }

    private void TxtOutputBaseName_TextChanged(object sender, TextChangedEventArgs e)
    {
        if (sender is TextBox tb && tb.IsKeyboardFocused && tb.DataContext is FileItem item)
        {
            item.IsManuallyEdited = true;
        }
    }

    private void DropZone_DragEnter(object sender, DragEventArgs e)
    {
        if (e.Data.GetDataPresent(DataFormats.FileDrop))
        {
            e.Effects = DragDropEffects.Copy;
            DropZone.BorderBrush = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#1B365D"));
            DropZone.Background = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#EFF6FF"));
        }
        else
        {
            e.Effects = DragDropEffects.None;
        }
        e.Handled = true;
    }

    private void DropZone_DragLeave(object sender, DragEventArgs e)
    {
        DropZone.BorderBrush = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#94A3B8"));
        DropZone.Background = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#F8FAFC"));
    }

    private void DropZone_Drop(object sender, DragEventArgs e)
    {
        DropZone_DragLeave(sender, e);
        if (e.Data.GetDataPresent(DataFormats.FileDrop) && e.Data.GetData(DataFormats.FileDrop) is string[] files)
        {
            AddFiles(files);
        }
    }

    private void BtnToday_Click(object sender, RoutedEventArgs e)
    {
        TxtSignatureDate.Text = AppSettings.FormatVietnameseDate(DateTime.Today);
        SaveSettingsFromUi();
        RefreshDefaultOutputNames();
        SetStatus($"Đã cập nhật ngày ký thành: {TxtSignatureDate.Text}");
    }

    private void TxtSignatureDate_TextChanged(object sender, TextChangedEventArgs e)
    {
        RefreshDefaultOutputNames();
    }

    private void TxtSetting_LostFocus(object sender, RoutedEventArgs e) => SaveSettingsFromUi();
    private void FormatRadio_Changed(object sender, RoutedEventArgs e) => SaveSettingsFromUi();
    private void ChkOpenAfterConvert_Changed(object sender, RoutedEventArgs e) => SaveSettingsFromUi();

    private void BtnPickOutputFolder_Click(object sender, RoutedEventArgs e)
    {
        var dialog = new OpenFolderDialog
        {
            Title = "Chọn thư mục lưu file sau chuyển đổi"
        };

        if (dialog.ShowDialog() == true)
        {
            TxtOutputFolder.Text = dialog.FolderName;
            SaveSettingsFromUi();
        }
    }

    private void BtnResetOutputFolder_Click(object sender, RoutedEventArgs e)
    {
        TxtOutputFolder.Text = string.Empty;
        SaveSettingsFromUi();
    }

    private async void BtnConvert_Click(object sender, RoutedEventArgs e)
    {
        if (_selectedFiles.Count == 0)
        {
            MessageBox.Show("Vui lòng chọn ít nhất 1 file Excel (.xlsx) trước khi chuyển đổi.",
                "Chưa có file", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        SaveSettingsFromUi();

        var overridesByFile = _matchedDescriptions
            .Where(d => d.NewDescription != d.OriginalDescription)
            .GroupBy(d => d.SourcePath, StringComparer.OrdinalIgnoreCase)
            .ToDictionary(
                g => g.Key,
                g => (IReadOnlyDictionary<int, string>)g
                    .SelectMany(group => group.TransactionIndices.Select(idx => (idx, group.NewDescription)))
                    .ToDictionary(x => x.idx, x => x.NewDescription),
                StringComparer.OrdinalIgnoreCase);

        var jobs = _selectedFiles
            .Select(f => (
                f.SourcePath,
                f.OutputBaseName,
                Overrides: overridesByFile.TryGetValue(f.SourcePath, out var map) ? map : null))
            .ToList();

        var outputFolder = string.IsNullOrWhiteSpace(TxtOutputFolder.Text) ? null : TxtOutputFolder.Text.Trim();
        var snapshot = new AppSettings
        {
            SignatureDateText = _settings.SignatureDateText,
            CompanyName = _settings.CompanyName,
            CompanyAddress = _settings.CompanyAddress,
            CompanyPhone = _settings.CompanyPhone,
            SelectedFormat = _settings.SelectedFormat,
            OpenAfterConvert = _settings.OpenAfterConvert,
            LastOutputFolder = _settings.LastOutputFolder
        };

        BtnConvert.IsEnabled = false;
        SetStatus($"Đang chuyển đổi {jobs.Count} file...");

        try
        {
            var results = await Task.Run(() =>
                jobs.Select(job => _converter.ConvertFile(
                    job.SourcePath,
                    snapshot,
                    outputFolder,
                    job.OutputBaseName,
                    job.Overrides)).ToList());

            var allOutputs = results.SelectMany(r => r.OutputFiles).ToList();
            if (allOutputs.Count > 0)
            {
                _lastGeneratedFolder = Path.GetDirectoryName(allOutputs[0]);
                BtnOpenOutputFolder.IsEnabled = !string.IsNullOrWhiteSpace(_lastGeneratedFolder);
            }

            int totalRaw = results.Sum(r => r.RawRowCount);
            int totalMerged = results.Sum(r => r.MergedRowCount);
            SetStatus($"Hoàn tất! Đã xử lý {results.Count} file ({totalRaw} dòng gốc -> gộp còn {totalMerged} dòng), tạo {allOutputs.Count} file kết quả.");

            if (snapshot.OpenAfterConvert && allOutputs.Count > 0)
            {
                OpenFileShell(allOutputs[0]);
            }
        }
        catch (IOException ioEx)
        {
            SetStatus("Lỗi đọc/ghi file (có thể file đang mở trong Excel).");
            MessageBox.Show(
                $"Không thể truy cập file. Vui lòng đóng file Excel đang mở và thử lại.\n\nChi tiết: {ioEx.Message}",
                "Lỗi file đang được sử dụng", MessageBoxButton.OK, MessageBoxImage.Warning);
        }
        catch (Exception ex)
        {
            SetStatus($"Lỗi chuyển đổi: {ex.Message}");
            MessageBox.Show($"Đã xảy ra lỗi khi chuyển đổi:\n{ex.Message}",
                "Lỗi chuyển đổi", MessageBoxButton.OK, MessageBoxImage.Error);
        }
        finally
        {
            BtnConvert.IsEnabled = true;
        }
    }

    private void BtnOpenOutputFolder_Click(object sender, RoutedEventArgs e)
    {
        if (!string.IsNullOrWhiteSpace(_lastGeneratedFolder) && Directory.Exists(_lastGeneratedFolder))
        {
            OpenFileShell(_lastGeneratedFolder);
        }
    }

    private static void OpenFileShell(string path)
    {
        Process.Start(new ProcessStartInfo
        {
            FileName = path,
            UseShellExecute = true
        });
    }

    private void SetStatus(string message)
    {
        TxtStatus.Text = message;
    }
}
