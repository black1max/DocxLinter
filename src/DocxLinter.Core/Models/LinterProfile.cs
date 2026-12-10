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
        Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping,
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
                },
                new StyleRuleEntry
                {
                    TargetStyleId = "Heading4",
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
                    TargetStyleId = "Heading5",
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
                    TargetStyleId = "Heading6",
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
    public bool UpdateFieldsOnOpen { get; set; }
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
    public HierarchicalBodyConfig HierarchicalBody { get; set; } = new();
    public FiguresRuleConfig Figures { get; set; } = new();
    public TablesRuleConfig Tables { get; set; } = new();
    public TextNormalizationConfig TextNormalization { get; set; } = new();
    public SecurityInspectionConfig Security { get; set; } = new();
    public ProseProofreadingConfig Prose { get; set; } = new();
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
    public bool DetectPlainTextNumberedHeadings { get; set; } = true;
    public bool DetectSubItemHeadings { get; set; } = true;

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

    public bool DetectHeadingNumberStyleMismatch { get; set; } = true;
    public bool AutoFixHeadingNumberStyleMismatch { get; set; } = true;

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
    public bool PreventBehindTextOverlap { get; set; } = true;
    public bool AutoFixBehindTextOverlap { get; set; } = true;
    public bool FixInlineExactLineSpacing { get; set; } = true;
    public bool GroupFigureWithCaption { get; set; } = true;
    public bool AutoFixGroupFigureWithCaption { get; set; } = true;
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
    public string? EastAsiaFontName { get; set; }
    public string? AsciiFontName { get; set; }
    public string? ColorHex { get; set; }
    public int? OutlineLevel { get; set; }
    public bool CreateIfMissing { get; set; } = true;
}

public sealed class HierarchicalBodyConfig
{
    public bool Enabled { get; set; }
    public bool AutoFix { get; set; } = true;
    public bool UseDedicatedBodyStyles { get; set; }
    public string DedicatedStyleIdPrefix { get; set; } = "BodyLevel";
    public int BaseLeftChars { get; set; }
    public int StepLeftCharsPerLevel { get; set; } = 100;
    public int MaxHeadingLevelForIndent { get; set; } = 4;
    public int BodyFirstLineChars { get; set; } = 100;
}

public sealed class TablesRuleConfig
{
    public bool Enabled { get; set; } = true;
    public bool AutoAddMissingCaption { get; set; } = true;
    public bool ConvertManualCaptionToField { get; set; } = true;
    public bool AutoUpdateCrossReferences { get; set; } = true;
    public bool RequireRepeatHeaderRow { get; set; } = true;
    public bool AutoFixRepeatHeaderRow { get; set; } = true;
    public int MinRowsForHeaderRepeat { get; set; } = 2;
    public bool PreventRowSplitAcrossPages { get; set; } = true;
    public bool AutoFixPreventRowSplit { get; set; } = true;
    public bool EnforceTableAlignment { get; set; } = true;
    public bool AutoFixTableAlignment { get; set; } = true;
    public bool DetectBrokenAndUnreferenced { get; set; } = true;

    public string CaptionPosition { get; set; } = "Above";
    public string CaptionStyleId { get; set; } = "Caption";
    public string LabelPrefix { get; set; } = "表 ";
    public bool IncludeChapterNumber { get; set; } = true;
    public int ChapterHeadingLevel { get; set; } = 1;
    public string ChapterSeparator { get; set; } = "-";
    public string Alignment { get; set; } = "Center";
    public bool RequireKeepCaptionWithTable { get; set; } = true;
    public bool FixFixedRowHeightWithDrawings { get; set; } = true;
}

public sealed class TextNormalizationConfig
{
    public bool Enabled { get; set; } = true;
    public bool UnifyPunctuation { get; set; } = true;
    public bool AutoFixPunctuation { get; set; } = true;
    public string CommaStyle { get; set; } = "、";
    public string PeriodStyle { get; set; } = "。";

    public bool NormalizeCharacterWidth { get; set; } = true;
    public bool AutoFixCharacterWidth { get; set; } = true;
    public bool ConvertFullWidthAlphanumericToHalfWidth { get; set; } = true;
    public bool ConvertHalfWidthKatakanaToFullWidth { get; set; } = true;

    public bool TrimTrailingSpaces { get; set; } = true;
    public bool AutoFixTrailingSpaces { get; set; } = true;
}

public sealed class SecurityInspectionConfig
{
    public bool Enabled { get; set; } = true;
    public bool InspectMetadata { get; set; } = true;
    public bool AutoFixMetadata { get; set; }
    public bool InspectComments { get; set; } = true;
    public bool AutoFixComments { get; set; }
    public bool InspectTrackedChanges { get; set; } = true;
    public bool AutoFixTrackedChanges { get; set; }
    public bool InspectHiddenText { get; set; } = true;
    public bool AutoFixHiddenText { get; set; }
}

public sealed class ProseProofreadingConfig
{
    public bool Enabled { get; set; } = true;

    // PRS-01: 文体の混在チェック (敬体 vs 常体)
    public bool CheckWritingStyleMix { get; set; } = true;
    public bool AutoFixWritingStyleMix { get; set; }
    public string PreferredWritingStyle { get; set; } = "Auto"; // "Auto" | "DesuMasu" | "DaDearu"

    // PRS-02: 表記ゆれ・ひらがな開き・カタカナ長音統一・カスタム用語辞書
    public bool UnifyOrthographyAndTerms { get; set; } = true;
    public bool AutoFixOrthographyAndTerms { get; set; } = true;
    public bool OpenAuxiliaryKanjiToHiragana { get; set; } = true;
    public bool UnifyKatakanaProlongedSound { get; set; } = true;
    public string KatakanaBarStyle { get; set; } = "WithBar"; // "WithBar" | "WithoutBar"
    public bool DetectIntraDocumentVariants { get; set; } = true;
    public List<TermReplacementEntry> CustomTerms { get; set; } = [];

    // PRS-03: 括弧・引用符の対応不一致検出
    public bool CheckBracketPairing { get; set; } = true;

    // PRS-04: 日本語の定番誤用・ら抜き/い抜き言葉・重言・冗長表現
    public bool CheckGrammarAndRedundancy { get; set; } = true;
    public bool AutoFixGrammarAndRedundancy { get; set; }
    public bool DetectRaNukiAndINuki { get; set; } = true;
    public bool DetectTautology { get; set; } = true;
    public bool DetectRedundantExpressions { get; set; } = true;

    // PRS-05: 可読性チェック (一文の長さ・読点過多・「の」連続・漢字連続)
    public bool CheckReadability { get; set; } = true;
    public int MaxSentenceLength { get; set; } = 100;
    public int MaxCommasPerSentence { get; set; } = 4;
    public int MaxConsecutiveNoParticles { get; set; } = 3;
    public int MaxConsecutiveKanji { get; set; } = 8;

    // PRS-06: 環境依存文字・丸数字・組文字・ローマ数字の検出と展開
    public bool CheckPlatformDependentChars { get; set; } = true;
    public bool AutoFixPlatformDependentChars { get; set; } = true;
    public bool ExpandCircledNumbers { get; set; } = true;
    public bool ExpandRomanNumerals { get; set; } = true;
}

public sealed class TermReplacementEntry
{
    public string Source { get; set; } = "";
    public string Target { get; set; } = "";
    public string? Note { get; set; }
}
