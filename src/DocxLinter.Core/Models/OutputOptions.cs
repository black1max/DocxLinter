namespace DocxLinter.Core.Models;

public enum OutputMode
{
    Clean,
    TrackChanges,
    CommentsOnly,
    ReportOnly
}

public enum ReportFormat
{
    Csv,
    Html,
    Json
}

public sealed class OutputOptions
{
    public OutputMode Mode { get; set; } = OutputMode.Clean;
    public ReportFormat ReportFormat { get; set; } = ReportFormat.Csv;
    public string? OutputPath { get; set; }
    public string AuthorName { get; set; } = "DocxLinter";
    public bool WriteAuditLog { get; set; } = true;
}

public sealed class AppliedFixRecord
{
    public string RuleId { get; set; } = "";
    public int ParagraphIndex { get; set; }
    public string PartLocation { get; set; } = "";
    public string Message { get; set; } = "";
}

public sealed class AuditLogRecord
{
    public DateTimeOffset TimestampUtc { get; set; } = DateTimeOffset.UtcNow;
    public string SourceFileName { get; set; } = "";
    public string OutputFileName { get; set; } = "";
    public string ProfileName { get; set; } = "";
    public string OutputMode { get; set; } = "";
    public int AppliedFixCount { get; set; }
    public int ValidationErrorCount { get; set; }
    public List<AppliedFixRecord> AppliedFixes { get; set; } = [];
    public List<FigureMapEntry> FigureNumberMappings { get; set; } = [];
    public List<FigureMapEntry> TableNumberMappings { get; set; } = [];
}

public sealed class WriteResult
{
    public string OutputPath { get; set; } = "";
    public string? AuditLogPath { get; set; }
    public int AppliedCount { get; set; }
    public int ValidationErrorCount { get; set; }
    public List<string> ValidationErrors { get; set; } = [];
}
