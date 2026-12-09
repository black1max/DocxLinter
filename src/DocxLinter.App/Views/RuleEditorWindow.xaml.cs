using System.Windows;
using DocxLinter.App.ViewModels;
using DocxLinter.Core.Models;
using Microsoft.Win32;

namespace DocxLinter.App.Views;

public partial class RuleEditorWindow : Window
{
    public RuleEditorViewModel ViewModel { get; }

    public RuleEditorWindow(LinterProfile currentProfile)
    {
        InitializeComponent();
        ViewModel = new RuleEditorViewModel(currentProfile);
        DataContext = ViewModel;
    }

    private void SaveJsonButton_Click(object sender, RoutedEventArgs e)
    {
        ViewModel.CommitChanges();
        var dlg = new SaveFileDialog
        {
            Filter = "ルール定義 JSON (*.json)|*.json",
            FileName = "custom-rule.json",
            Title = "編集したルールを JSON として保存"
        };
        if (dlg.ShowDialog() == true)
        {
            ViewModel.Profile.SaveToFile(dlg.FileName);
            MessageBox.Show("ルール JSON を保存しました。", "DocxLinter", MessageBoxButton.OK, MessageBoxImage.Information);
        }
    }

    private void ApplyButton_Click(object sender, RoutedEventArgs e)
    {
        ViewModel.CommitChanges();
        DialogResult = true;
        Close();
    }

    private void AddCustomTerm_Click(object sender, RoutedEventArgs e)
    {
        var item = ViewModel.AddCustomTerm();
        CustomTermsGrid.SelectedItem = item;
        CustomTermsGrid.ScrollIntoView(item);
    }

    private void RemoveCustomTerm_Click(object sender, RoutedEventArgs e)
    {
        if (CustomTermsGrid.SelectedItem is TermReplacementEntry item)
        {
            ViewModel.RemoveCustomTerm(item);
        }
    }

    private void CancelButton_Click(object sender, RoutedEventArgs e)
    {
        DialogResult = false;
        Close();
    }
}
