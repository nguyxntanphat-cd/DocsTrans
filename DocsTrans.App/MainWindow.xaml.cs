using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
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

public partial class MainWindow : Window
{
    private readonly SettingsStore _settingsStore = new();
    private readonly OriginalExcelReader _reader = new();
    private readonly DocumentConverter _converter = new();
    private readonly ObservableCollection<FileItem> _selectedFiles = new();
    private AppSettings _settings;
    private bool _isInitializing = true;
    private string? _lastGeneratedFolder;

    public MainWindow()
    {
        InitializeComponent();
        LstFiles.ItemsSource = _selectedFiles;
        _settings = _settingsStore.Load();
        ApplySettingsToUi();
        _isInitializing = false;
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
                customerName = _reader.ReadCustomerName(path);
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
        if (added > 0)
        {
            SetStatus($"Đã thêm {added} file. Tổng cộng {_selectedFiles.Count} file sẵn sàng chuyển đổi.");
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
        UpdateFileListVisibility();
        SetStatus("Đã xóa danh sách file.");
    }

    private void BtnRemoveFile_Click(object sender, RoutedEventArgs e)
    {
        if (sender is Button btn && btn.Tag is FileItem item)
        {
            _selectedFiles.Remove(item);
            UpdateFileListVisibility();
            SetStatus($"Đã xóa \"{item.SourceFileName}\". Còn {_selectedFiles.Count} file.");
        }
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

        var jobs = _selectedFiles
            .Select(f => (f.SourcePath, f.OutputBaseName))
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
                jobs.Select(job => _converter.ConvertFile(job.SourcePath, snapshot, outputFolder, job.OutputBaseName)).ToList());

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
