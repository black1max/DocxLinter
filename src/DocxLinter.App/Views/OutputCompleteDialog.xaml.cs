using System.Diagnostics;
using System.IO;
using System.Windows;
using DocxLinter.Core.Models;

namespace DocxLinter.App.Views;

public partial class OutputCompleteDialog : Window
{
    private readonly string _primaryOutputPath;
    private readonly string? _auditLogPath;

    public OutputCompleteDialog(IReadOnlyList<WriteResult> results)
    {
        InitializeComponent();

        var first = results[0];
        _primaryOutputPath = first.OutputPath;
        _auditLogPath = first.AuditLogPath;

        if (results.Count == 1)
        {
            HeaderText.Text = "出力が完了しました";
            SummaryText.Text =
                $"出力ファイル: {Path.GetFileName(first.OutputPath)}\n" +
                $"適用・出力件数: {first.AppliedCount} 件\n" +
                $"XML スキーマ検証エラー: {first.ValidationErrorCount} 件";
        }
        else
        {
            HeaderText.Text = $"{results.Count} ファイルの一括出力が完了しました";
            int totalApplied = results.Sum(r => r.AppliedCount);
            int totalValErrors = results.Sum(r => r.ValidationErrorCount);
            SummaryText.Text =
                $"処理ファイル数: {results.Count} 件\n" +
                $"合計適用件数: {totalApplied} 件\n" +
                $"XML スキーマ検証エラー合計: {totalValErrors} 件";
        }

        OpenFileButton.IsEnabled = File.Exists(_primaryOutputPath);
        OpenFolderButton.IsEnabled = File.Exists(_primaryOutputPath) || Directory.Exists(Path.GetDirectoryName(_primaryOutputPath));
        OpenAuditButton.Visibility = !string.IsNullOrEmpty(_auditLogPath) && File.Exists(_auditLogPath)
            ? Visibility.Visible
            : Visibility.Collapsed;
    }

    private void OpenFileButton_Click(object sender, RoutedEventArgs e)
    {
        if (File.Exists(_primaryOutputPath))
        {
            Process.Start(new ProcessStartInfo(_primaryOutputPath) { UseShellExecute = true });
        }
    }

    private void OpenFolderButton_Click(object sender, RoutedEventArgs e)
    {
        if (File.Exists(_primaryOutputPath))
        {
            Process.Start(new ProcessStartInfo("explorer.exe", $"/select,\"{_primaryOutputPath}\"") { UseShellExecute = true });
        }
        else
        {
            var dir = Path.GetDirectoryName(_primaryOutputPath);
            if (!string.IsNullOrEmpty(dir) && Directory.Exists(dir))
            {
                Process.Start(new ProcessStartInfo(dir) { UseShellExecute = true });
            }
        }
    }

    private void OpenAuditButton_Click(object sender, RoutedEventArgs e)
    {
        if (!string.IsNullOrEmpty(_auditLogPath) && File.Exists(_auditLogPath))
        {
            Process.Start(new ProcessStartInfo(_auditLogPath) { UseShellExecute = true });
        }
    }

    private void CloseButton_Click(object sender, RoutedEventArgs e)
    {
        Close();
    }
}
