using System.Text.Json;
using System.Text.Json.Serialization;

namespace DocxLinter.Core.Models;

public sealed class LinterProfile
{
    public string ProfileName { get; set; } = "日本語技術仕様書・標準ルール";
    public string Version { get; set; } = "1.1";
    public string? TemplatePath { get; set; }
    public ProfileOptions Options { get; set; } = new();
    public RulesConfig Rules { get; set; } = new();
    public List<TemplateStyleSnapshot> TemplateStyles { get; set; } = [];

    private static readonly JsonSerializerOptions JsonOptions = new()
    {
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        WriteIndented = true,
        ReadCommentHandling = JsonCommentHandling.Skip,
        AllowTrailingCommas = true,
        Converters = { new JsonStringEnumConverter(JsonNamingPolicy.CamelCase) }
    };

    public static LinterProfile LoadFromFile(string path)
    {
        var json = File.ReadAllText(path);
        return FromJson(json);
    }

    public static LinterProfile FromJson(string json)
    {
        return JsonSerializer.Deserialize<LinterProfile>(json, JsonOptions)
            ?? throw new InvalidDataException("ルール定義JSONの読み込みに失敗しました。");
    }

    public string ToJson() => JsonSerializer.Serialize(this, JsonOptions);

    public void SaveToFile(string path)
    {
        var dir = Path.GetDirectoryName(path);
        if (!string.IsNullOrWhiteSpace(dir))
        {
            Directory.CreateDirectory(dir);
        }
        File.WriteAllText(path, ToJson());
    }

    public static LinterProfile CreateDefault() => new()
    {
        ProfileName = "日本語技術仕様書・標準ルール",
        Version = "1.1",
        Options = new ProfileOptions(),
        Rules = new RulesConfig
        {
            StyleRules =
            [
                new StyleRuleEntry
                {
                    TargetStyleId = "Normal",
                    AllowDirectIndentOverride = false,
                    AllowDirectFontOverride = true,
                    AllowDirectSpacingOverride = false,
                    ExpectedIndent = new ExpectedIndentConfig
                    {
                        LeftChars = 0,
                        FirstLineChars = 100,
                        RightChars = 0
                    },
                    ToleranceTwips = 20
                },
                new StyleRuleEntry
                {
                    TargetStyleId = "Heading1",
                    AllowDirectIndentOverride = false,
                    AllowDirectFontOverride = false,
                    AllowDirectSpacingOverride = false,
                    RequireKeepNext = true,
                    ExpectedIndent = new ExpectedIndentConfig
                    {
                        LeftChars = 0,
                        FirstLineChars = 0,
                        RightChars = 0
                    },
                    ToleranceTwips = 20
                },
                new StyleRuleEntry
                {
                    TargetStyleId = "Heading2",
                    AllowDirectIndentOverride = false,
                    AllowDirectFontOverride = false,
                    AllowDirectSpacingOverride = false,
                    RequireKeepNext = true,
                    ExpectedIndent = new ExpectedIndentConfig
                    {
                        LeftChars = 0,
                        FirstLineChars = 0,
                        RightChars = 0
                    },
                    ToleranceTwips = 20
                },
                new StyleRuleEntry
                {
                    TargetStyleId = "Heading3",
                    AllowDirectIndentOverride = false,
                    AllowDirectFontOverride = false,
                    AllowDirectSpacingOverride = false,
                    RequireKeepNext = true,
                    ExpectedIndent = new ExpectedIndentConfig
                    {
                        LeftChars = 0,
                        FirstLineChars = 0,
                        RightChars = 0
                    },
                    ToleranceTwips = 20
                }
            ]
        }
    };
}

public sealed class ProfileOptions
{
    public bool IgnoreTables { get; set; } = true;
    public bool IgnoreHeadersAndFooters { get; set; } = true;
    public bool IgnoreTextBoxes { get; set; } = true;
    public bool ProtectParagraphsWithDrawingsFromBodyIndent { get; set; } = true;
}

public sealed class RulesConfig
{
    public PseudoIndentRuleConfig PseudoIndent { get; set; } = new();
    public IndentNormalizationConfig IndentNormalization { get; set; } = new();
    public List<StyleRuleEntry> StyleRules { get; set; } = [];
    public StyleCleanupConfig StyleCleanup { get; set; } = new();
    public StructureRuleConfig Structure { get; set; } = new();
    public EmptyParagraphsConfig EmptyParagraphs { get; set; } = new();
    public ParagraphCleanupConfig ParagraphCleanup { get; set; } = new();
    public FiguresRuleConfig Figures { get; set; } = new();
}

public sealed class PseudoIndentRuleConfig
{
    public bool Enabled { get; set; } = true;
    public bool AutoFix { get; set; } = true;
    public bool DetectFullWidthSpace { get; set; } = true;
    public bool DetectHalfWidthSpace { get; set; } = true;
    public int MinHalfWidthSpaces { get; set; } = 2;
    public bool DetectLeadingTabs { get; set; } = true;
    public int ConvertToFirstLineChars { get; set; } = 100;
}

public sealed class IndentNormalizationConfig
{
    public bool UnifyUnitsEnabled { get; set; } = true;
    public bool UnifyUnitsAutoFix { get; set; } = true;
    public int SnapStepChars { get; set; } = 50;
    public int SnapToleranceTwips { get; set; } = 30;

    public bool HangingIndentEnabled { get; set; } = true;
    public bool HangingIndentAutoFix { get; set; } = true;
    public int DefaultHangingTwips { get; set; } = 420;

    public bool RemoveRightIndentEnabled { get; set; } = true;
    public bool RemoveRightIndentAutoFix { get; set; } = true;
    public int MaxUnexpectedRightTwips { get; set; } = 0;
}

public sealed class StyleRuleEntry
{
    public string TargetStyleId { get; set; } = "Normal";
    public bool AllowDirectIndentOverride { get; set; }
    public bool AllowDirectFontOverride { get; set; } = true;
    public bool AllowDirectSpacingOverride { get; set; }
    public bool? RequireKeepNext { get; set; }
    public ExpectedIndentConfig? ExpectedIndent { get; set; }
    public int ToleranceTwips { get; set; } = 20;
}

public sealed class ExpectedIndentConfig
{
    public int? LeftChars { get; set; }
    public int? FirstLineChars { get; set; }
    public int? RightChars { get; set; }
    public int? HangingTwips { get; set; }
    public int? LeftTwips { get; set; }
    public int? FirstLineTwips { get; set; }
    public int? RightTwips { get; set; }
}

public sealed class StyleCleanupConfig
{
    public bool DetectPseudoHeadings { get; set; } = true;
    public bool AutoFixPseudoHeadings { get; set; }
    public double MinHeadingFontSizePt { get; set; } = 12.0;

    public bool CleanUnusedAndDuplicateStyles { get; set; } = true;
    public bool AutoFixDuplicateStyles { get; set; } = true;

    public bool SyncWithTemplateStyles { get; set; } = true;
    public bool AutoFixTemplateSync { get; set; } = true;
}

public sealed class StructureRuleConfig
{
    public bool DetectHeadingLevelSkip { get; set; } = true;
    public bool AutoFixHeadingLevelSkip { get; set; }

    public bool DetectMixedHeadingNumbers { get; set; } = true;
    public bool AutoFixMixedHeadingNumbers { get; set; } = true;

    public bool UnifyBulletLists { get; set; } = true;
    public bool AutoFixBulletLists { get; set; } = true;
    public int BulletBaseIndentTwips { get; set; } = 420;
    public int BulletHangingTwips { get; set; } = 210;
}

public sealed class EmptyParagraphsConfig
{
    public bool Enabled { get; set; } = true;
    public int MaxConsecutiveAllowed { get; set; } = 1;
    public bool AutoFix { get; set; } = true;
    public int ReplacementSpacingAfterTwips { get; set; } = 120;
}

public sealed class ParagraphCleanupConfig
{
    public bool DetectSoftLineBreakMisuse { get; set; } = true;
    public bool AutoFixSoftLineBreaks { get; set; }
    public int MinSoftBreaksToFlag { get; set; } = 1;

    public bool RequireHeadingKeepNext { get; set; } = true;
    public bool AutoFixHeadingKeepNext { get; set; } = true;
}

public sealed class FiguresRuleConfig
{
    public bool Enabled { get; set; } = true;
    public bool AutoAddMissingCaption { get; set; } = true;
    public bool ConvertManualCaptionToField { get; set; } = true;
    public bool AutoUpdateCrossReferences { get; set; } = true;
    public bool AlignAndKeepTogether { get; set; } = true;
    public bool AutoFixAlignAndKeepTogether { get; set; } = true;
    public bool DetectBrokenAndUnreferenced { get; set; } = true;

    public string CaptionPosition { get; set; } = "Below";
    public string CaptionStyleId { get; set; } = "Caption";
    public string LabelPrefix { get; set; } = "図 ";
    public bool IncludeChapterNumber { get; set; } = true;
    public int ChapterHeadingLevel { get; set; } = 1;
    public string ChapterSeparator { get; set; } = "-";
    public string Alignment { get; set; } = "Center";
    public bool RequireKeepWithNext { get; set; } = true;
    public double MinImageWidthPt { get; set; } = 50;
    public double MinImageHeightPt { get; set; } = 50;
}

public sealed class TemplateStyleSnapshot
{
    public string StyleId { get; set; } = "";
    public string? CanonicalKey { get; set; }
    public int? LeftTwips { get; set; }
    public int? LeftChars { get; set; }
    public int? FirstLineTwips { get; set; }
    public int? FirstLineChars { get; set; }
    public int? HangingTwips { get; set; }
    public int? RightTwips { get; set; }
    public int? SpacingBeforeTwips { get; set; }
    public int? SpacingAfterTwips { get; set; }
    public bool? KeepNext { get; set; }
    public string? Justification { get; set; }
    public double? FontSizePt { get; set; }
    public bool? IsBold { get; set; }
    public string? FontName { get; set; }
}
