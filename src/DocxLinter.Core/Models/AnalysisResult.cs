namespace DocxLinter.Core.Models;

public sealed class FigureMapEntry
{
    public int FigureParagraphIndex { get; set; }
    public int? CaptionParagraphIndex { get; set; }
    public string? OldLabel { get; set; }
    public string NewLabel { get; set; } = "";
    public string BookmarkName { get; set; } = "";
    public string CaptionTitle { get; set; } = "";
    public bool HasCaption { get; set; }
    public bool IsManualCaption { get; set; }
    public int ReferenceCount { get; set; }
    public string ChapterNumber { get; set; } = "";
    public int SequenceInChapterOrDoc { get; set; }
}

public sealed class AnalysisResult
{
    public string FilePath { get; set; } = "";
    public string ProfileName { get; set; } = "";
    public int TotalParagraphs { get; set; }
    public int TotalFigures { get; set; }
    public int TotalTables { get; set; }
    public long ElapsedMilliseconds { get; set; }
    public List<DiagnosticItem> Diagnostics { get; set; } = [];
    public List<DocumentOutlineNode> OutlineNodes { get; set; } = [];
    public List<FigureMapEntry> FigureMappings { get; set; } = [];
    public List<FigureMapEntry> TableMappings { get; set; } = [];

    public int TotalViolations => Diagnostics.Count;
    public int AutoFixableCount => Diagnostics.Count(d => d.CanAutoFix);
}
