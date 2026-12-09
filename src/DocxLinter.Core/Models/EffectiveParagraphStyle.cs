namespace DocxLinter.Core.Models;

public sealed class EffectiveParagraphStyle
{
    public string? StyleId { get; set; }
    public string CanonicalStyleKey { get; set; } = "Normal";
    public int? HeadingLevel { get; set; }
    public int? OutlineLevel { get; set; }

    public int LeftTwips { get; set; }
    public int? LeftChars { get; set; }
    public int RightTwips { get; set; }
    public int? RightChars { get; set; }
    public int FirstLineTwips { get; set; }
    public int? FirstLineChars { get; set; }
    public int HangingTwips { get; set; }
    public int? HangingChars { get; set; }

    public int StyleLeftTwips { get; set; }
    public int? StyleLeftChars { get; set; }
    public int StyleRightTwips { get; set; }
    public int StyleFirstLineTwips { get; set; }
    public int? StyleFirstLineChars { get; set; }
    public int StyleHangingTwips { get; set; }

    public int? SpacingBeforeTwips { get; set; }
    public int? SpacingAfterTwips { get; set; }
    public int? StyleSpacingBeforeTwips { get; set; }
    public int? StyleSpacingAfterTwips { get; set; }
    public int? LineSpacingTwips { get; set; }
    public string LineRule { get; set; } = "auto";
    public int? StyleLineSpacingTwips { get; set; }
    public string StyleLineRule { get; set; } = "auto";

    public string Justification { get; set; } = "Left";
    public bool KeepNext { get; set; }
    public bool StyleKeepNext { get; set; }

    public double FontSizePt { get; set; } = 10.5;
    public double StyleFontSizePt { get; set; } = 10.5;
    public bool IsBold { get; set; }
    public bool StyleIsBold { get; set; }
    public string? FontName { get; set; }
    public string? StyleFontName { get; set; }
    public string? StyleEastAsiaFontName { get; set; }
    public string? StyleAsciiFontName { get; set; }
    public string? StyleColorHex { get; set; }

    public int? NumId { get; set; }
    public int? Ilvl { get; set; }
    public bool IsBulletList { get; set; }
    public bool IsNumberedList { get; set; }
    public int? NumberingTabStopTwips { get; set; }

    public bool HasDirectIndentOverride { get; set; }
    public bool HasDirectSpacingOverride { get; set; }
    public bool HasDirectFontOverride { get; set; }
    public bool HasDirectKeepNextOverride { get; set; }
    public bool HasDirectJustificationOverride { get; set; }
}
