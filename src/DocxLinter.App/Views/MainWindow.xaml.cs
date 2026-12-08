using System.Windows;
using System.Windows.Input;
using DocxLinter.App.ViewModels;

namespace DocxLinter.App.Views;

public partial class MainWindow : Window
{
    private HelpWindow? _helpWindow;

    public MainWindow()
    {
        InitializeComponent();
    }

    private void Window_PreviewKeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.F1)
        {
            OpenHelpWindow();
            e.Handled = true;
        }
    }

    private void HelpButton_Click(object sender, RoutedEventArgs e)
    {
        OpenHelpWindow();
    }

    private void OpenHelpWindow()
    {
        if (_helpWindow is not null && _helpWindow.IsLoaded)
        {
            _helpWindow.Activate();
            return;
        }

        _helpWindow = new HelpWindow { Owner = this };
        _helpWindow.Closed += (_, _) => _helpWindow = null;
        _helpWindow.Show();
    }

    private void ExitMenuItem_Click(object sender, RoutedEventArgs e)
    {
        Close();
    }

    private void AboutMenuItem_Click(object sender, RoutedEventArgs e)
    {
        MessageBox.Show(
            "DocxLinter\n\n" +
            "DOCX 書式校正・自動整形アプリケーション\n" +
            "ランタイム: .NET 10 / WPF + Open XML SDK v3\n" +
            "設計方針: 非破壊・実効値ベース解析・XMLスキーマ検証対応",
            "バージョン情報 - DocxLinter",
            MessageBoxButton.OK,
            MessageBoxImage.Information);
    }

    private void RibbonTabItem_PreviewMouseLeftButtonDown(object sender, MouseButtonEventArgs e)
    {
        if (!ViewModel.IsRibbonExpanded)
        {
            ViewModel.IsRibbonExpanded = true;
        }
    }

    private MainViewModel ViewModel => (MainViewModel)DataContext;

    private void Window_DragOver(object sender, DragEventArgs e)
    {
        if (e.Data.GetDataPresent(DataFormats.FileDrop))
        {
            e.Effects = DragDropEffects.Copy;
            e.Handled = true;
        }
    }

    private void Window_Drop(object sender, DragEventArgs e)
    {
        if (e.Data.GetData(DataFormats.FileDrop) is string[] paths && paths.Length > 0)
        {
            ViewModel.AddFilesFromPaths(paths);
        }
    }

    private void OutlineTree_SelectedItemChanged(object sender, RoutedPropertyChangedEventArgs<object> e)
    {
        ViewModel.SelectedOutlineNode = e.NewValue as OutlineNodeViewModel;
    }

    private void DiagnosticsGrid_MouseDoubleClick(object sender, MouseButtonEventArgs e)
    {
        if (ViewModel.SelectedDiagnostic is not null)
        {
            ViewModel.OpenInWordCommand.Execute(ViewModel.SelectedDiagnostic);
        }
    }
}
