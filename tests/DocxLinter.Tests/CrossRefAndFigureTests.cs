using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxLinter.Core.Engine;
using DocxLinter.Core.Models;
using DocxLinter.Core.Services;
using Xunit;

namespace DocxLinter.Tests;

public sealed class CrossRefAndFigureTests : IDisposable
{
    private readonly string _tempDir = Path.Combine(Path.GetTempPath(), "DocxLinterFigTests_" + Guid.NewGuid().ToString("N"));

    public CrossRefAndFigureTests()
    {
        Directory.CreateDirectory(_tempDir);
    }

    public void Dispose()
    {
        try { Directory.Delete(_tempDir, true); } catch { }
    }

    [Fact]
    public void Fig01_To_Fig05_FullPipeline_WorksAndSetsUpdateFields()
    {
        var path = Path.Combine(_tempDir, "figures.docx");
        using (var doc = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.Document = new Document(new Body());
            SampleDocumentGenerator.AddDefaultStyles(main);
            var body = main.Document.Body!;

            body.AppendChild(SampleDocumentGenerator.CreateStyledParagraph("Heading1", "1. 概要"));
            // Large figure without caption (FIG-01 + FIG-04)
            body.AppendChild(SampleDocumentGenerator.CreateDrawingParagraph(3000000L, 2000000L, "Fig1"));
            // Small icon (<50pt, must be ignored)
            body.AppendChild(SampleDocumentGenerator.CreateDrawingParagraph(200000L, 200000L, "Icon"));

            // Chapter 2 + manual caption (FIG-02) + manual cross-ref (FIG-03) + broken ref (FIG-05)
            body.AppendChild(SampleDocumentGenerator.CreateStyledParagraph("Heading1", "2. 構成"));
            body.AppendChild(SampleDocumentGenerator.CreateDrawingParagraph(3000000L, 2000000L, "Fig2"));
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("図1 システム構成図"));
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("詳細は図1および図99を参照してください。"));

            main.Document.Save();
        }

        var profile = LinterProfile.CreateDefault();
        var orch = new AnalysisOrchestrator();
        var res = orch.AnalyzeFile(path, profile);

        Assert.Equal(2, res.TotalFigures); // Small icon excluded
        Assert.Contains(res.Diagnostics, d => d.RuleId == "FIG-01");
        Assert.Contains(res.Diagnostics, d => d.RuleId == "FIG-02");
        Assert.Contains(res.Diagnostics, d => d.RuleId == "FIG-03");
        Assert.Contains(res.Diagnostics, d => d.RuleId == "FIG-04");
        Assert.Contains(res.Diagnostics, d => d.RuleId == "FIG-05"); // broken ref "図99" + unreferenced Fig 1-1

        var outPath = Path.Combine(_tempDir, "figures_clean.docx");
        var writeRes = orch.ApplyAndWrite(path, res, profile, new OutputOptions
        {
            Mode = OutputMode.Clean,
            OutputPath = outPath,
            WriteAuditLog = true
        });

        Assert.Equal(0, writeRes.ValidationErrorCount);
        Assert.NotNull(writeRes.AuditLogPath);
        Assert.True(File.Exists(writeRes.AuditLogPath));

        // Verify <w:updateFields w:val="true"/> and REF / SEQ fields in output
        using var outDoc = WordprocessingDocument.Open(outPath, false);
        var settings = outDoc.MainDocumentPart!.DocumentSettingsPart?.Settings;
        var updateFields = settings?.GetFirstChild<UpdateFieldsOnOpen>();
        Assert.NotNull(updateFields);
        Assert.True(updateFields.Val?.Value ?? false);

        var allFields = outDoc.MainDocumentPart.Document!.Body!
            .Descendants<Paragraph>()
            .SelectMany(FieldBuilder.ParseFields)
            .ToList();

        Assert.Contains(allFields, f => f.FieldType == ParsedFieldType.Seq);
        Assert.Contains(allFields, f => f.FieldType == ParsedFieldType.Ref);
    }
}
