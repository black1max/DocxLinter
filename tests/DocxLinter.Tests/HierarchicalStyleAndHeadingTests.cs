using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxLinter.Core.Models;
using DocxLinter.Core.Services;
using Xunit;

namespace DocxLinter.Tests;

public sealed class HierarchicalStyleAndHeadingTests : IDisposable
{
    private readonly string _tempDir = Path.Combine(Path.GetTempPath(), "DocxLinterHierTests_" + Guid.NewGuid().ToString("N"));

    public HierarchicalStyleAndHeadingTests()
    {
        Directory.CreateDirectory(_tempDir);
    }

    public void Dispose()
    {
        try { Directory.Delete(_tempDir, true); } catch { }
    }

    private string CreateDocx(string name, Action<MainDocumentPart, Body> populate)
    {
        var path = Path.Combine(_tempDir, name);
        using (var doc = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.Document = new Document(new Body());
            SampleDocumentGenerator.AddDefaultStyles(main);
            populate(main, main.Document.Body!);
            main.Document.Save();
        }
        return path;
    }

    [Fact]
    public void PlainTextHeadings_ChaptersSectionsSubsectionsSubitems_AreDetectedAndConvertedToHeading1To6()
    {
        var path = CreateDocx("plain_headings.docx", (_, body) =>
        {
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("第1章 システム構成"));
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("第1節 ネットワーク設計"));
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("第1項 ルーティング方針"));
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("第1目 詳細パラメータ"));
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("(1) タイムアウト設定"));
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("ア. 再試行回数"));
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("これは通常の本文段落であり、句点で終わるため見出しになりません。"));
        });

        var profile = LinterProfile.CreateDefault();
        profile.Rules.StyleCleanup.AutoFixPseudoHeadings = true;

        var orch = new AnalysisOrchestrator();
        var res = orch.AnalyzeFile(path, profile);

        Assert.Equal(6, res.Diagnostics.Count(d => d.RuleId == "STY-02"));

        var outPath = Path.Combine(_tempDir, "plain_headings_clean.docx");
        var writeRes = orch.ApplyAndWrite(path, res, profile, new OutputOptions { Mode = OutputMode.Clean, OutputPath = outPath });
        Assert.Equal(0, writeRes.ValidationErrorCount);

        using var outDoc = WordprocessingDocument.Open(outPath, false);
        var paras = outDoc.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().ToList();
        Assert.Equal("Heading1", paras[0].ParagraphProperties?.ParagraphStyleId?.Val?.Value);
        Assert.Equal("Heading2", paras[1].ParagraphProperties?.ParagraphStyleId?.Val?.Value);
        Assert.Equal("Heading3", paras[2].ParagraphProperties?.ParagraphStyleId?.Val?.Value);
        Assert.Equal("Heading4", paras[3].ParagraphProperties?.ParagraphStyleId?.Val?.Value);
        Assert.Equal("Heading5", paras[4].ParagraphProperties?.ParagraphStyleId?.Val?.Value);
        Assert.Equal("Heading6", paras[5].ParagraphProperties?.ParagraphStyleId?.Val?.Value);
        Assert.Equal("Normal", paras[6].ParagraphProperties?.ParagraphStyleId?.Val?.Value);
    }

    [Fact]
    public void MismatchedHeadingStyle_Str04_ReassignsCorrectHeadingLevel()
    {
        var path = CreateDocx("str04.docx", (_, body) =>
        {
            body.AppendChild(SampleDocumentGenerator.CreateStyledParagraph("Heading1", "1. 概要"));
            // 1.1.1 is level 3, but mistakenly styled as Heading2
            body.AppendChild(SampleDocumentGenerator.CreateStyledParagraph("Heading2", "1.1.1 誤って見出し2になっている項"));
            // 第1節 is level 2, but mistakenly styled as Heading3
            body.AppendChild(SampleDocumentGenerator.CreateStyledParagraph("Heading3", "第1節 誤って見出し3になっている節"));
        });

        var profile = LinterProfile.CreateDefault();
        var orch = new AnalysisOrchestrator();
        var res = orch.AnalyzeFile(path, profile);

        Assert.Equal(2, res.Diagnostics.Count(d => d.RuleId == "STR-04"));

        var outPath = Path.Combine(_tempDir, "str04_clean.docx");
        var writeRes = orch.ApplyAndWrite(path, res, profile, new OutputOptions { Mode = OutputMode.Clean, OutputPath = outPath });
        Assert.Equal(0, writeRes.ValidationErrorCount);

        using var outDoc = WordprocessingDocument.Open(outPath, false);
        var paras = outDoc.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().ToList();
        Assert.Equal("Heading3", paras[1].ParagraphProperties?.ParagraphStyleId?.Val?.Value);
        Assert.Equal("Heading2", paras[2].ParagraphProperties?.ParagraphStyleId?.Val?.Value);
    }

    [Fact]
    public void HierarchicalBodyIndent_Ind05_StepsIndentAndDedicatedStylesByHeadingDepth()
    {
        var path = CreateDocx("hier_body.docx", (_, body) =>
        {
            body.AppendChild(SampleDocumentGenerator.CreateStyledParagraph("Heading1", "1. 第1章"));
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("章直下の本文段落です。"));
            body.AppendChild(SampleDocumentGenerator.CreateStyledParagraph("Heading2", "1.1 第1節"));
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("節直下の本文段落です。"));
            body.AppendChild(SampleDocumentGenerator.CreateStyledParagraph("Heading3", "1.1.1 第1項"));
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("項直下の本文段落です。"));
        });

        // Mode A: Stepped LeftChars (0 -> 100 -> 200)
        var profile = LinterProfile.CreateDefault();
        profile.Rules.HierarchicalBody.Enabled = true;
        profile.Rules.HierarchicalBody.UseDedicatedBodyStyles = false;
        profile.Rules.HierarchicalBody.StepLeftCharsPerLevel = 100;
        profile.Rules.HierarchicalBody.BodyFirstLineChars = 100;

        var orch = new AnalysisOrchestrator();
        var res = orch.AnalyzeFile(path, profile);
        Assert.Contains(res.Diagnostics, d => d.RuleId == "IND-05");

        var cleanOut = Path.Combine(_tempDir, "hier_body_clean.docx");
        var writeRes = orch.ApplyAndWrite(path, res, profile, new OutputOptions { Mode = OutputMode.Clean, OutputPath = cleanOut });
        Assert.Equal(0, writeRes.ValidationErrorCount);

        using (var outDoc = WordprocessingDocument.Open(cleanOut, false))
        {
            var paras = outDoc.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().ToList();
            Assert.Equal(0, paras[1].ParagraphProperties?.Indentation?.LeftChars?.Value ?? 0);
            Assert.Equal(100, paras[3].ParagraphProperties?.Indentation?.LeftChars?.Value);
            Assert.Equal(200, paras[5].ParagraphProperties?.Indentation?.LeftChars?.Value);
        }

        // Mode B: Dedicated BodyLevel1..3 styles + TrackChanges
        profile.Rules.HierarchicalBody.UseDedicatedBodyStyles = true;
        var res2 = orch.AnalyzeFile(path, profile);
        var trackOut = Path.Combine(_tempDir, "hier_body_tracked.docx");
        var trackWrite = orch.ApplyAndWrite(path, res2, profile, new OutputOptions { Mode = OutputMode.TrackChanges, OutputPath = trackOut });
        Assert.Equal(0, trackWrite.ValidationErrorCount);

        using (var trackedDoc = WordprocessingDocument.Open(trackOut, false))
        {
            var paras = trackedDoc.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().ToList();
            Assert.Equal("BodyLevel1", paras[1].ParagraphProperties?.ParagraphStyleId?.Val?.Value);
            Assert.Equal("BodyLevel2", paras[3].ParagraphProperties?.ParagraphStyleId?.Val?.Value);
            Assert.Equal("BodyLevel3", paras[5].ParagraphProperties?.ParagraphStyleId?.Val?.Value);
            Assert.True(trackedDoc.MainDocumentPart.Document.Body.Descendants<ParagraphPropertiesChange>().Any());
        }
    }

    [Fact]
    public void TemplateSync_Sty04_SyncsFontsSizesBoldAndCreatesMissingHeadingStyles()
    {
        var tplPath = Path.Combine(_tempDir, "master.dotx");
        using (var tplDoc = WordprocessingDocument.Create(tplPath, WordprocessingDocumentType.Template))
        {
            var main = tplDoc.AddMainDocumentPart();
            main.Document = new Document(new Body());
            SampleDocumentGenerator.AddDefaultStyles(main);
            var styles = main.StyleDefinitionsPart!.Styles!;

            var h1 = styles.Elements<Style>().First(s => s.StyleId == "Heading1");
            h1.StyleRunProperties = new StyleRunProperties
            {
                RunFonts = new RunFonts { EastAsia = "Yu Gothic", Ascii = "Segoe UI" },
                Bold = new Bold(),
                Color = new Color { Val = "0F766E" },
                FontSize = new FontSize { Val = "36" }, // 18pt
                FontSizeComplexScript = new FontSizeComplexScript { Val = "36" }
            };

            // Add Heading4 to template (missing from target document)
            styles.AppendChild(new Style
            {
                Type = StyleValues.Paragraph,
                StyleId = "Heading4",
                StyleName = new StyleName { Val = "heading 4" },
                BasedOn = new BasedOn { Val = "Normal" },
                StyleParagraphProperties = new StyleParagraphProperties
                {
                    KeepNext = new KeepNext(),
                    OutlineLevel = new OutlineLevel { Val = 3 }
                },
                StyleRunProperties = new StyleRunProperties
                {
                    Bold = new Bold(),
                    FontSize = new FontSize { Val = "21" }
                }
            });
            main.Document.Save();
        }

        var docPath = CreateDocx("target.docx", (_, body) =>
        {
            body.AppendChild(SampleDocumentGenerator.CreateStyledParagraph("Heading1", "1. 見出し"));
        });

        var profile = TemplateRuleImporter.ImportFromTemplate(tplPath);
        var orch = new AnalysisOrchestrator();
        var res = orch.AnalyzeFile(docPath, profile);

        Assert.Contains(res.Diagnostics, d => d.RuleId == "STY-04" && d.Fix?.TargetStyleId == "Heading1");
        Assert.Contains(res.Diagnostics, d => d.RuleId == "STY-04" && d.Fix?.TargetStyleId == "Heading4");

        var outPath = Path.Combine(_tempDir, "target_synced.docx");
        var writeRes = orch.ApplyAndWrite(docPath, res, profile, new OutputOptions { Mode = OutputMode.Clean, OutputPath = outPath });
        Assert.Equal(0, writeRes.ValidationErrorCount);

        using var outDoc = WordprocessingDocument.Open(outPath, false);
        var outStyles = outDoc.MainDocumentPart!.StyleDefinitionsPart!.Styles!;
        var outH1 = outStyles.Elements<Style>().First(s => s.StyleId == "Heading1");
        Assert.Equal("Yu Gothic", outH1.StyleRunProperties?.RunFonts?.EastAsia?.Value);
        Assert.Equal("36", outH1.StyleRunProperties?.FontSize?.Val?.Value);
        Assert.Equal("0F766E", outH1.StyleRunProperties?.Color?.Val?.Value);
        Assert.Contains(outStyles.Elements<Style>(), s => s.StyleId == "Heading4");
    }
}
