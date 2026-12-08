using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Input;
using DocxLinter.App.Services;

namespace DocxLinter.App.Views;

public partial class HelpWindow : Window
{
    private readonly string _manualPath;
    private string _markdownContent = "";

    public HelpWindow()
    {
        InitializeComponent();
        _manualPath = AppPaths.ResolveSubPath("docs", "USER_MANUAL.md");
        LoadManual();
    }

    private void LoadManual(string? searchKeyword = null)
    {
        if (!File.Exists(_manualPath))
        {
            OpenExternalButton.IsEnabled = false;
            var fallback = new FlowDocument(
                new Paragraph(new Run("取扱説明書ファイル (docs\\USER_MANUAL.md) が見つかりません。"))
                {
                    FontSize = 15,
                    FontWeight = FontWeights.SemiBold,
                    Margin = new Thickness(24)
                });
            ManualViewer.Document = fallback;
            TocList.ItemsSource = null;
            return;
        }

        if (string.IsNullOrEmpty(_markdownContent))
        {
            _markdownContent = File.ReadAllText(_manualPath);
        }

        var (doc, sections, firstMatch) = MarkdownFlowDocumentBuilder.Build(_markdownContent, searchKeyword);
        ManualViewer.Document = doc;
        TocList.ItemsSource = sections;
        firstMatch?.BringIntoView();
    }

    private void TocList_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (TocList.SelectedItem is ManualSectionItem item)
        {
            item.TargetBlock.BringIntoView();
        }
    }

    private void SearchButton_Click(object sender, RoutedEventArgs e)
    {
        LoadManual(SearchBox.Text);
    }

    private void ClearSearchButton_Click(object sender, RoutedEventArgs e)
    {
        SearchBox.Text = "";
        LoadManual(null);
    }

    private void SearchBox_KeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Enter)
        {
            LoadManual(SearchBox.Text);
        }
    }

    private void OpenExternalButton_Click(object sender, RoutedEventArgs e)
    {
        if (!File.Exists(_manualPath)) return;
        Process.Start(new ProcessStartInfo(_manualPath) { UseShellExecute = true });
    }
}
