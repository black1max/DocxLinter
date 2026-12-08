using DocumentFormat.OpenXml.Packaging;
using DocxLinter.Core.Engine;
using DocxLinter.Core.Models;

namespace DocxLinter.Core.Services;

public sealed class AnalysisOrchestrator
{
    private readonly RuleEngine _ruleEngine = new();
    private readonly DocumentWriter _writer = new();

    public AnalysisResult AnalyzeFile(string filePath, LinterProfile profile)
    {
        if (!File.Exists(filePath))
            throw new FileNotFoundException("対象の .docx ファイルが見つかりません。", filePath);

        // Open read-only via shared stream to avoid locking or modifying original
        using var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var ms = new MemoryStream();
        fs.CopyTo(ms);
        ms.Position = 0;

        using var doc = WordprocessingDocument.Open(ms, false);
        return _ruleEngine.Analyze(doc, filePath, profile);
    }

    public WriteResult ApplyAndWrite(
        string sourcePath,
        AnalysisResult analysis,
        LinterProfile profile,
        OutputOptions options)
    {
        if (options.Mode == OutputMode.ReportOnly)
        {
            var reportPath = options.OutputPath ??
                Path.Combine(
                    Path.GetDirectoryName(sourcePath) ?? ".",
                    Path.GetFileNameWithoutExtension(sourcePath) + "_report." + options.ReportFormat.ToString().ToLowerInvariant());

            ReportExporter.Export(analysis, reportPath, options.ReportFormat);
            return new WriteResult
            {
                OutputPath = reportPath,
                AppliedCount = analysis.Diagnostics.Count
            };
        }

        return _writer.Write(sourcePath, analysis, profile, options);
    }
}
