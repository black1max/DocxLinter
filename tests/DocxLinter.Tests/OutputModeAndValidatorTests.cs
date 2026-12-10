using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxLinter.Core.Models;
using DocxLinter.Core.Services;
using Xunit;

namespace DocxLinter.Tests;

public sealed class OutputModeAndValidatorTests : IDisposable
{
    private readonly string _tempDir = Path.Combine(Path.GetTempPath(), "DocxLinterOutTests_" + Guid.NewGuid().ToString("N"));

    public OutputModeAndValidatorTests()
    {
        Directory.CreateDirectory(_tempDir);
    }

    public void Dispose()
    {
        try { Directory.Delete(_tempDir, true); } catch { }
    }

    [Fact]
    public void AllFourOutputModes_ProduceValidOutputs()
    {
        var samplePath = Path.Combine(_tempDir, "sample.docx");
        SampleDocumentGenerator.GenerateSampleDocument(samplePath);

        // Source sample itself must be schema-valid
        using (var srcDoc = WordprocessingDocument.Open(samplePath, false))
        {
            var srcErrors = new OpenXmlValidator(FileFormatVersions.Office2019).Validate(srcDoc).ToList();
            Assert.Empty(srcErrors);
        }

        var profile = LinterProfile.CreateDefault();
        var orch = new AnalysisOrchestrator();
        var analysis = orch.AnalyzeFile(samplePath, profile);
        Assert.True(analysis.TotalViolations > 0);

        // 1. Clean Mode
        var cleanRes = orch.ApplyAndWrite(samplePath, analysis, profile, new OutputOptions
        {
            Mode = OutputMode.Clean,
            OutputPath = Path.Combine(_tempDir, "sample_cleaned.docx")
        });
        Assert.Equal(0, cleanRes.ValidationErrorCount);
        Assert.True(cleanRes.AppliedCount > 0);

        // 2. Track Changes Mode
        var trackRes = orch.ApplyAndWrite(samplePath, analysis, profile, new OutputOptions
        {
            Mode = OutputMode.TrackChanges,
            OutputPath = Path.Combine(_tempDir, "sample_tracked.docx")
        });
        Assert.True(trackRes.ValidationErrorCount == 0, string.Join("\n", trackRes.ValidationErrors));
        using (var trackedDoc = WordprocessingDocument.Open(trackRes.OutputPath, false))
        {
            var body = trackedDoc.MainDocumentPart!.Document!.Body!;
            Assert.True(
                body.Descendants<ParagraphPropertiesChange>().Any() ||
                body.Descendants<InsertedRun>().Any() ||
                body.Descendants<DeletedRun>().Any());
        }

        // 3. Comments Only Mode
        var commentRes = orch.ApplyAndWrite(samplePath, analysis, profile, new OutputOptions
        {
            Mode = OutputMode.CommentsOnly,
            OutputPath = Path.Combine(_tempDir, "sample_commented.docx")
        });
        Assert.Equal(0, commentRes.ValidationErrorCount);
        using (var cDoc = WordprocessingDocument.Open(commentRes.OutputPath, false))
        {
            var commentsPart = cDoc.MainDocumentPart!.WordprocessingCommentsPart;
            Assert.NotNull(commentsPart);
            Assert.True(commentsPart.Comments!.Elements<Comment>().Any());
        }

        // 4. Reports (CSV, HTML, JSON)
        var csvPath = Path.Combine(_tempDir, "report.csv");
        var htmlPath = Path.Combine(_tempDir, "report.html");
        var jsonPath = Path.Combine(_tempDir, "report.json");
        ReportExporter.Export(analysis, csvPath, ReportFormat.Csv);
        ReportExporter.Export(analysis, htmlPath, ReportFormat.Html);
        ReportExporter.Export(analysis, jsonPath, ReportFormat.Json);

        Assert.True(File.Exists(csvPath) && new FileInfo(csvPath).Length > 0);
        Assert.True(File.Exists(htmlPath) && File.ReadAllText(htmlPath).Contains("<table"));
        Assert.True(File.Exists(jsonPath) && File.ReadAllText(jsonPath).Contains("diagnostics"));
    }

    [Fact]
    public void DeselectedDiagnostic_IsNotApplied()
    {
        var samplePath = Path.Combine(_tempDir, "selective.docx");
        SampleDocumentGenerator.GenerateSampleDocument(samplePath);

        var profile = LinterProfile.CreateDefault();
        var orch = new AnalysisOrchestrator();
        var analysis = orch.AnalyzeFile(samplePath, profile);

        foreach (var d in analysis.Diagnostics)
        {
            d.IsSelected = false;
        }

        var cleanRes = orch.ApplyAndWrite(samplePath, analysis, profile, new OutputOptions
        {
            Mode = OutputMode.Clean,
            OutputPath = Path.Combine(_tempDir, "selective_out.docx")
        });

        Assert.Equal(0, cleanRes.AppliedCount);
        Assert.Equal(0, cleanRes.ValidationErrorCount);
    }

    [Fact]
    public void AuditLogJson_ContainsUnescapedFullWidthJapaneseCharacters()
    {
        var samplePath = Path.Combine(_tempDir, "audit_unicode.docx");
        SampleDocumentGenerator.GenerateSampleDocument(samplePath);

        var profile = LinterProfile.CreateDefault();
        var orch = new AnalysisOrchestrator();
        var analysis = orch.AnalyzeFile(samplePath, profile);

        var cleanRes = orch.ApplyAndWrite(samplePath, analysis, profile, new OutputOptions
        {
            Mode = OutputMode.Clean,
            OutputPath = Path.Combine(_tempDir, "audit_unicode_cleaned.docx"),
            WriteAuditLog = true
        });

        Assert.NotNull(cleanRes.AuditLogPath);
        Assert.True(File.Exists(cleanRes.AuditLogPath));
        var json = File.ReadAllText(cleanRes.AuditLogPath!, System.Text.Encoding.UTF8);

        Assert.Contains("日本語技術仕様書・標準ルール", json);
        Assert.Contains("図 1-1", json);
        Assert.DoesNotContain("\\u30", json, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("\\u56", json, StringComparison.OrdinalIgnoreCase);
    }
}
