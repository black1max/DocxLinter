using CommunityToolkit.Mvvm.ComponentModel;
using DocxLinter.Core.Models;

namespace DocxLinter.App.ViewModels;

public sealed partial class DiagnosticItemViewModel : ObservableObject
{
    public DiagnosticItem Model { get; }

    public DiagnosticItemViewModel(DiagnosticItem model)
    {
        Model = model;
        _isSelected = model.IsSelected;
    }

    public bool IsSelected
    {
        get => _isSelected;
        set
        {
            if (SetProperty(ref _isSelected, value))
            {
                Model.IsSelected = value;
            }
        }
    }
    private bool _isSelected;

    public string LocationLabel => Model.LocationLabel;
    public string RuleId => Model.RuleId;
    public string RuleName => Model.RuleName;
    public DiagnosticSeverity Severity => Model.Severity;
    public string SeverityLabel => Model.Severity switch
    {
        DiagnosticSeverity.Error => "エラー",
        DiagnosticSeverity.Warning => "警告",
        _ => "情報"
    };
    public string Message => Model.Message;
    public string ExcerptText => Model.ExcerptText;
    public bool CanAutoFix => Model.CanAutoFix;
    public int ParagraphIndex => Model.ParagraphIndex;
    public IReadOnlyList<PropertyComparison> Comparisons => Model.Comparisons;
}
