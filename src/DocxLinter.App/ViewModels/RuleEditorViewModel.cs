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

    public RuleEditorViewModel(LinterProfile currentProfile)
    {
        Profile = LinterProfile.FromJson(currentProfile.ToJson());
    }
}
