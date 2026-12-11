using System.IO;
using System.Text;
using System.Text.Json;
using System.Windows;
using DocxLinter.App.Services;
using DocxLinter.Core.Models;

namespace DocxLinter.App.Views;

public partial class AuditLogViewerWindow : Window
{
    private static readonly JsonSerializerOptions ReadJsonOptions = new()
    {
        PropertyNameCaseInsensitive = true
    };

    private readonly string _auditLogPath;
    private readonly string _rawJson;

    public AuditLogViewerWindow(string auditLogPath)
    {
        InitializeComponent();
        _auditLogPath = auditLogPath;
        _rawJson = File.Exists(auditLogPath)
            ? File.ReadAllText(auditLogPath, Encoding.UTF8)
            : "";

        RawJsonTextBox.Text = _rawJson;
        FileTitleText.Text = Path.GetFileName(auditLogPath);

        AuditLogRecord? record = null;
        if (!string.IsNullOrWhiteSpace(_rawJson))
        {
            try
            {
                record = JsonSerializer.Deserialize<AuditLogRecord>(_rawJson, ReadJsonOptions);
            }
            catch
            {
                // Keep raw JSON visible even if externally edited
            }
        }

        if (record is not null)
        {
            var localTime = record.TimestampUtc.ToLocalTime().ToString("yyyy-MM-dd HH:mm:ss");
            MetaDetailText.Text =
                $"出力日時: {localTime}   /   プロファイル: {record.ProfileName}   /   モード: {record.OutputMode}\n" +
                $"対象: {record.SourceFileName} → {record.OutputFileName}";
            CountsText.Text =
                $"適用件数: {record.AppliedFixCount} 件\n" +
                $"XML 検証エラー: {record.ValidationErrorCount} 件";

            FixesGrid.ItemsSource = record.AppliedFixes;

            var combinedMappings = new List<FigureMapEntry>();
            combinedMappings.AddRange(record.FigureNumberMappings);
            combinedMappings.AddRange(record.TableNumberMappings);
            if (combinedMappings.Count > 0)
            {
                MappingsExpander.Header = $"図番・表番号マッピング ({combinedMappings.Count} 件)";
                MappingsGrid.ItemsSource = combinedMappings;
                MappingsExpander.Visibility = Visibility.Visible;
            }
            else
            {
                MappingsExpander.Visibility = Visibility.Collapsed;
            }
        }
        else
        {
            MetaDetailText.Text = $"ファイルパス: {auditLogPath}";
            CountsText.Text = "JSON 解析不可（原文タブを参照）";
            MappingsExpander.Visibility = Visibility.Collapsed;
        }
    }

    private void OpenInNotepadButton_Click(object sender, RoutedEventArgs e)
    {
        ShellFileOpener.OpenInNotepad(_auditLogPath);
    }

    private void CopyJsonButton_Click(object sender, RoutedEventArgs e)
    {
        if (!string.IsNullOrEmpty(_rawJson))
        {
            Clipboard.SetText(_rawJson);
        }
    }

    private void OpenFolderButton_Click(object sender, RoutedEventArgs e)
    {
        ShellFileOpener.SelectInExplorer(_auditLogPath);
    }

    private void CloseButton_Click(object sender, RoutedEventArgs e)
    {
        Close();
    }
}
