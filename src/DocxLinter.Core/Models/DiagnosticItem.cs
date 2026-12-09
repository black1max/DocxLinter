namespace DocxLinter.Core.Models;

public enum DiagnosticSeverity
{
    Info,
    Warning,
    Error
}

public enum FixKind
{
    None,
    RemovePseudoIndentAndSetFirstLine,
    NormalizeIndentUnits,
    AlignHangingIndent,
    RemoveRightIndent,
    StripDirectFormattingOverride,
    AssignHeadingStyle,
    ConsolidateDuplicateStyles,
    SyncStyleWithTemplate,
    AdjustHeadingLevel,
    RemoveDuplicateManualHeadingNumber,
    UnifyBulletList,
    RemoveExcessEmptyParagraph,
    SplitSoftLineBreaks,
    AddHeadingKeepNext,
    InsertMissingFigureCaption,
    ConvertManualCaptionToField,
    UpdateOrLinkCrossReference,
    AlignAndKeepFigureWithCaption,
    ApplyHierarchicalBodyStyleAndIndent,
    InsertMissingTableCaption,
    ConvertManualTableCaptionToField,
    ConfigureTableLayoutAndHeader,
    NormalizePunctuation,
    NormalizeCharacterWidth,
    TrimTrailingSpaces,
    ScrubDocumentMetadata,
    RemoveExistingComments,
    AcceptExistingRevisions,
    RemoveHiddenText,
    UnifyWritingStyle,
    ApplyProseTermReplacement,
    FixGrammarAndRedundancy,
    ExpandPlatformDependentChars,
    ConvertFloatingFigureWrapToTopAndBottom,
    FixInlineFigureExactLineSpacing,
    GroupFigureAndExistingCaption
}

public sealed class PropertyComparison
{
    public string PropertyName { get; set; } = "";
    public string CurrentEffectiveValue { get; set; } = "";
    public string ExpectedOrFixedValue { get; set; } = "";
}

public sealed class FixDescriptor
{
    public FixKind Kind { get; set; }
    public string? TargetStyleId { get; set; }
    public int? IntParam1 { get; set; }
    public int? IntParam2 { get; set; }
    public int? IntParam3 { get; set; }
    public string? StringParam1 { get; set; }
    public string? StringParam2 { get; set; }
    public string? StringParam3 { get; set; }
    public bool BoolParam1 { get; set; }
    public TemplateStyleSnapshot? StyleSnapshot { get; set; }
}

public sealed class DiagnosticItem
{
    public Guid Id { get; set; } = Guid.NewGuid();
    public string FilePath { get; set; } = "";
    public int ParagraphIndex { get; set; }
    public int? TableIndex { get; set; }
    public int? PageNumber { get; set; }
    public string PartLocation { get; set; } = "Body";
    public string RuleId { get; set; } = "";
    public string RuleName { get; set; } = "";
    public DiagnosticSeverity Severity { get; set; } = DiagnosticSeverity.Warning;
    public string Message { get; set; } = "";
    public string ExcerptText { get; set; } = "";
    public bool CanAutoFix { get; set; }
    public bool IsSelected { get; set; }
    public List<PropertyComparison> Comparisons { get; set; } = [];
    public FixDescriptor? Fix { get; set; }

    public string LocationLabel =>
        PartLocation == "Style"
            ? "スタイル定義"
            : PartLocation == "Metadata"
                ? "文書メタデータ"
                : PartLocation == "TableElement" && TableIndex.HasValue
                    ? $"表 #{TableIndex}"
                    : PageNumber.HasValue
                        ? $"P.{PageNumber} (#{ParagraphIndex})"
                        : $"段落 {ParagraphIndex}";
}
