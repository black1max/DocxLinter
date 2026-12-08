using System.Collections.ObjectModel;
using CommunityToolkit.Mvvm.ComponentModel;
using DocxLinter.Core.Models;

namespace DocxLinter.App.ViewModels;

public sealed partial class OutlineNodeViewModel : ObservableObject
{
    public DocumentOutlineNode Model { get; }

    public string Title => Model.Title;
    public OutlineNodeKind Kind => Model.Kind;
    public int ParagraphIndex => Model.ParagraphIndex;
    public int ViolationCount => Model.ViolationCount;
    public bool HasViolations => Model.ViolationCount > 0;
    public string DisplayTitle => HasViolations ? $"{Title} [! {ViolationCount}]" : Title;

    public ObservableCollection<OutlineNodeViewModel> Children { get; } = [];

    [ObservableProperty]
    private bool _isExpanded = true;

    public OutlineNodeViewModel(DocumentOutlineNode model)
    {
        Model = model;
        foreach (var child in model.Children)
        {
            Children.Add(new OutlineNodeViewModel(child));
        }
    }
}
