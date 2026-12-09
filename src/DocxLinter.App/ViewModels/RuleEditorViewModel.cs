using System.Collections.ObjectModel;
using DocxLinter.Core.Models;

namespace DocxLinter.App.ViewModels;

public sealed class RuleEditorViewModel
{
    public LinterProfile Profile { get; }

    public string[] CaptionPositions { get; } = ["Below", "Above"];
    public string[] TableCaptionPositions { get; } = ["Above", "Below"];
    public string[] CommaStyles { get; } = ["、", "，"];
    public string[] PeriodStyles { get; } = ["。", "．"];
    public string[] Alignments { get; } = ["Center", "Left", "Right"];
    public string[] WritingStyles { get; } = ["Auto", "DesuMasu", "DaDearu"];
    public string[] KatakanaBarStyles { get; } = ["WithBar", "WithoutBar"];

    public ObservableCollection<TermReplacementEntry> CustomTerms { get; } = [];

    public RuleEditorViewModel(LinterProfile currentProfile)
    {
        Profile = LinterProfile.FromJson(currentProfile.ToJson());
        foreach (var entry in Profile.Rules.Prose.CustomTerms)
        {
            CustomTerms.Add(new TermReplacementEntry
            {
                Source = entry.Source,
                Target = entry.Target,
                Note = entry.Note
            });
        }
    }

    public TermReplacementEntry AddCustomTerm()
    {
        var entry = new TermReplacementEntry { Source = "", Target = "", Note = "" };
        CustomTerms.Add(entry);
        return entry;
    }

    public void RemoveCustomTerm(TermReplacementEntry? item)
    {
        if (item is not null)
            CustomTerms.Remove(item);
    }

    public void CommitChanges()
    {
        Profile.Rules.Prose.CustomTerms = CustomTerms
            .Where(t => !string.IsNullOrWhiteSpace(t.Source))
            .Select(t => new TermReplacementEntry
            {
                Source = t.Source.Trim(),
                Target = t.Target?.Trim() ?? "",
                Note = string.IsNullOrWhiteSpace(t.Note) ? null : t.Note.Trim()
            })
            .ToList();
    }
}
