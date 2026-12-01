using DocsTrans.Core.Models;

namespace DocsTrans.Core.Services;

public sealed class DocumentConverter
{
    private readonly OriginalExcelReader _reader = new();
    private readonly StandardAimExporter _standardExporter = new();
    private readonly FriendlyStatementExporter _friendlyExporter = new();

    public ConversionResult ConvertFile(
        string sourcePath,
        AppSettings settings,
        string? outputDirectory = null,
        string? customBaseFileName = null,
        IReadOnlyDictionary<int, string>? descriptionOverrides = null)
    {
        var statement = _reader.Read(sourcePath);

        if (descriptionOverrides is not null && descriptionOverrides.Count > 0)
        {
            foreach (var (index, newDescription) in descriptionOverrides)
            {
                if (index >= 0 && index < statement.Transactions.Count)
                {
                    statement.Transactions[index].Description = newDescription;
                }
            }
        }

        var targetDir = !string.IsNullOrWhiteSpace(outputDirectory)
            ? outputDirectory
            : Path.GetDirectoryName(sourcePath) ?? Environment.CurrentDirectory;

        Directory.CreateDirectory(targetDir);

        var baseName = !string.IsNullOrWhiteSpace(customBaseFileName)
            ? OutputFileNameHelper.SanitizeFileName(customBaseFileName)
            : OutputFileNameHelper.BuildDefaultBaseName(statement.CustomerName, sourcePath, settings.SignatureDateText);

        var outputs = new List<string>();

        if (settings.SelectedFormat == ExportFormat.StandardAim)
        {
            var outPath = BuildSafeOutputPath(targetDir, $"{baseName}.xlsx", sourcePath);
            _standardExporter.Export(statement, settings, outPath);
            outputs.Add(outPath);
        }
        else if (settings.SelectedFormat == ExportFormat.CustomerFriendly)
        {
            var outPath = BuildSafeOutputPath(targetDir, $"{baseName}.xlsx", sourcePath);
            _friendlyExporter.Export(statement, settings, outPath);
            outputs.Add(outPath);
        }
        else if (settings.SelectedFormat == ExportFormat.Both)
        {
            var standardPath = BuildSafeOutputPath(targetDir, $"{baseName}.xlsx", sourcePath);
            _standardExporter.Export(statement, settings, standardPath);
            outputs.Add(standardPath);

            var friendlyPath = BuildSafeOutputPath(targetDir, $"{baseName} - ThanThien.xlsx", sourcePath);
            _friendlyExporter.Export(statement, settings, friendlyPath);
            outputs.Add(friendlyPath);
        }

        return new ConversionResult(sourcePath, outputs, statement.RawTransactionCount, statement.Transactions.Count);
    }

    private static string BuildSafeOutputPath(string targetDir, string fileName, string sourcePath)
    {
        var candidate = Path.Combine(targetDir, fileName);
        if (string.Equals(Path.GetFullPath(candidate), Path.GetFullPath(sourcePath), StringComparison.OrdinalIgnoreCase))
        {
            var stem = Path.GetFileNameWithoutExtension(fileName);
            candidate = Path.Combine(targetDir, $"{stem}_Out.xlsx");
        }
        return candidate;
    }
}
