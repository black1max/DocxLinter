using System.Diagnostics;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxLinter.Core.Models;
using DocxLinter.Core.Services;
using Xunit;

namespace DocxLinter.Tests;

public sealed class PerformanceBenchmarkTests : IDisposable
{
    private readonly string _tempDir = Path.Combine(Path.GetTempPath(), "DocxLinterPerf_" + Guid.NewGuid().ToString("N"));

    public PerformanceBenchmarkTests()
    {
        Directory.CreateDirectory(_tempDir);
    }

    public void Dispose()
    {
        try { Directory.Delete(_tempDir, true); } catch { }
    }

    [Fact]
    public void AnalyzeAndClean_3000ParagraphsAnd50Figures_CompletesUnder2Seconds()
    {
        var path = Path.Combine(_tempDir, "large_100pages.docx");
        using (var doc = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.Document = new Document(new Body());
            SampleDocumentGenerator.AddDefaultStyles(main);
            var body = main.Document.Body!;

            int figCount = 0;
            for (int ch = 1; ch <= 10; ch++)
            {
                body.AppendChild(SampleDocumentGenerator.CreateStyledParagraph("Heading1", $"{ch}. 第{ch}章"));
                for (int p = 0; p < 294; p++)
                {
                    if (p % 60 == 0 && figCount < 50)
                    {
                        figCount++;
                        body.AppendChild(SampleDocumentGenerator.CreateDrawingParagraph(3000000L, 1800000L, $"Fig{figCount}"));
                        body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph($"図{figCount} サンプル図"));
                    }
                    else if (p % 15 == 0)
                    {
                        body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("　擬似インデントを含む段落テキストです。"));
                    }
                    else
                    {
                        body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph($"第{ch}章の本文段落 {p} です。"));
                    }
                }
            }
            main.Document.Save();
        }

        var profile = LinterProfile.CreateDefault();
        var orch = new AnalysisOrchestrator();

        // Warm-up JIT on a small sample
        var warmupPath = Path.Combine(_tempDir, "warmup.docx");
        SampleDocumentGenerator.GenerateSampleDocument(warmupPath);
        var warmRes = orch.AnalyzeFile(warmupPath, profile);
        orch.ApplyAndWrite(warmupPath, warmRes, profile, new OutputOptions
        {
            Mode = OutputMode.Clean,
            OutputPath = Path.Combine(_tempDir, "warmup_out.docx"),
            WriteAuditLog = false
        });

        var sw = Stopwatch.StartNew();
        var analysis = orch.AnalyzeFile(path, profile);
        var writeRes = orch.ApplyAndWrite(path, analysis, profile, new OutputOptions
        {
            Mode = OutputMode.Clean,
            OutputPath = Path.Combine(_tempDir, "large_100pages_cleaned.docx"),
            WriteAuditLog = true
        });
        sw.Stop();

        Assert.True(analysis.TotalParagraphs >= 3000);
        Assert.Equal(50, analysis.TotalFigures);
        Assert.Equal(0, writeRes.ValidationErrorCount);
        Assert.True(sw.ElapsedMilliseconds < 2000, $"Expected < 2000 ms, actual: {sw.ElapsedMilliseconds} ms");
    }
}
