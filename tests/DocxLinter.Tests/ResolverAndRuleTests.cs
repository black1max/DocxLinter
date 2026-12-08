using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxLinter.Core.Models;
using DocxLinter.Core.Services;
using MathML = DocumentFormat.OpenXml.Math;
using Xunit;

namespace DocxLinter.Tests;

public sealed class ResolverAndRuleTests : IDisposable
{
    private readonly string _tempDir = Path.Combine(Path.GetTempPath(), "DocxLinterTests_" + Guid.NewGuid().ToString("N"));

    public ResolverAndRuleTests()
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
            SampleDocumentGenerator.AddSampleNumbering(main);
            populate(main, main.Document.Body!);
            main.Document.Save();
        }
        return path;
    }

    [Fact]
    public void Ind01_DetectsAndFixes_PseudoIndentSpacesAndTabs()
    {
        var path = CreateDocx("ind01.docx", (_, body) =>
        {
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("　　全角スペース2個で字下げされた段落です。"));
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("   半角スペース3個で字下げされた段落です。"));
            body.AppendChild(new Paragraph(
                new ParagraphProperties(new ParagraphStyleId { Val = "Normal" }),
                new Run(new TabChar()),
                new Run(new Text("タブで字下げされた段落です。"))));
        });

        var orch = new AnalysisOrchestrator();
        var profile = LinterProfile.CreateDefault();
        var res = orch.AnalyzeFile(path, profile);

        Assert.Equal(3, res.Diagnostics.Count(d => d.RuleId == "IND-01"));

        var outPath = Path.Combine(_tempDir, "ind01_clean.docx");
        var writeRes = orch.ApplyAndWrite(path, res, profile, new OutputOptions { Mode = OutputMode.Clean, OutputPath = outPath });
        Assert.Equal(0, writeRes.ValidationErrorCount);

        var after = orch.AnalyzeFile(outPath, profile);
        Assert.DoesNotContain(after.Diagnostics, d => d.RuleId == "IND-01");
    }

    [Fact]
    public void Ind02_Ind03_Ind04_DetectAndFix()
    {
        var path = CreateDocx("ind234.docx", (_, body) =>
        {
            // IND-02: Twips without Chars + off-grid
            body.AppendChild(new Paragraph(
                new ParagraphProperties(
                    new ParagraphStyleId { Val = "Normal" },
                    new Indentation { FirstLine = "205", Right = "180" }),
                new Run(new Text("単位混在と右インデントがある段落"))));

            // IND-03: Hanging indent without matching tab stop
            body.AppendChild(new Paragraph(
                new ParagraphProperties(
                    new ParagraphStyleId { Val = "Normal" },
                    new Indentation { Left = "420", Hanging = "210" }),
                new Run(new Text("・\tぶら下げ段落"))));
        });

        var orch = new AnalysisOrchestrator();
        var profile = LinterProfile.CreateDefault();
        // Allow direct indent override for this test so IND-02/03/04 fire cleanly
        profile.Rules.StyleRules.Clear();

        var res = orch.AnalyzeFile(path, profile);
        Assert.Contains(res.Diagnostics, d => d.RuleId == "IND-02");
        Assert.Contains(res.Diagnostics, d => d.RuleId == "IND-03");
        Assert.Contains(res.Diagnostics, d => d.RuleId == "IND-04");

        var outPath = Path.Combine(_tempDir, "ind234_clean.docx");
        var writeRes = orch.ApplyAndWrite(path, res, profile, new OutputOptions { Mode = OutputMode.Clean, OutputPath = outPath });
        Assert.Equal(0, writeRes.ValidationErrorCount);
    }

    [Fact]
    public void Sty01_Sty02_Sty03_Sty04_DetectAndFix()
    {
        var tplPath = Path.Combine(_tempDir, "template.dotx");
        using (var tplDoc = WordprocessingDocument.Create(tplPath, WordprocessingDocumentType.Template))
        {
            var main = tplDoc.AddMainDocumentPart();
            main.Document = new Document(new Body());
            SampleDocumentGenerator.AddDefaultStyles(main);
            var h1 = main.StyleDefinitionsPart!.Styles!.Elements<Style>().First(s => s.StyleId == "Heading1");
            h1.StyleParagraphProperties ??= new StyleParagraphProperties();
            h1.StyleParagraphProperties.KeepNext = new KeepNext();
            main.Document.Save();
        }

        var path = CreateDocx("sty.docx", (main, body) =>
        {
            // Add duplicate unused style for STY-03
            main.StyleDefinitionsPart!.Styles!.AppendChild(new Style
            {
                Type = StyleValues.Paragraph,
                StyleId = "Normal1",
                StyleName = new StyleName { Val = "Normal1" },
                BasedOn = new BasedOn { Val = "Normal" }
            });

            // STY-01: direct indent override on Normal
            body.AppendChild(new Paragraph(
                new ParagraphProperties(
                    new ParagraphStyleId { Val = "Normal" },
                    new Indentation { Left = "400" }),
                new Run(new Text("直接書式上書き"))));

            // STY-02: pseudo heading
            body.AppendChild(new Paragraph(
                new ParagraphProperties(new ParagraphStyleId { Val = "Normal" }),
                new Run(new RunProperties(new Bold(), new FontSize { Val = "28" }), new Text("1. 擬似見出し"))));

            // Use Heading1 so PAR-03 / STY-04 inspect it
            body.AppendChild(SampleDocumentGenerator.CreateStyledParagraph("Heading1", "第1章"));
        });

        var profile = TemplateRuleImporter.ImportFromTemplate(tplPath);
        profile.Rules.StyleCleanup.AutoFixPseudoHeadings = true;

        var orch = new AnalysisOrchestrator();
        var res = orch.AnalyzeFile(path, profile);

        Assert.Contains(res.Diagnostics, d => d.RuleId == "STY-01");
        Assert.Contains(res.Diagnostics, d => d.RuleId == "STY-02");
        Assert.Contains(res.Diagnostics, d => d.RuleId == "STY-03");
        Assert.Contains(res.Diagnostics, d => d.RuleId == "STY-04");

        var outPath = Path.Combine(_tempDir, "sty_clean.docx");
        var writeRes = orch.ApplyAndWrite(path, res, profile, new OutputOptions { Mode = OutputMode.Clean, OutputPath = outPath });
        Assert.Equal(0, writeRes.ValidationErrorCount);
    }

    [Fact]
    public void Str01_Str02_Str03_And_Par01_Par02_Par03_Work()
    {
        var path = CreateDocx("str_par.docx", (main, body) =>
        {
            // Give Heading2 numbering for STR-02
            var h2 = main.StyleDefinitionsPart!.Styles!.Elements<Style>().First(s => s.StyleId == "Heading2");
            h2.StyleParagraphProperties ??= new StyleParagraphProperties();
            h2.StyleParagraphProperties.NumberingProperties = new NumberingProperties(
                new NumberingLevelReference { Val = 0 },
                new NumberingId { Val = 1 }); // Just to test numbering presence

            // Make numId 1 decimal for heading test, and add bullet numId 2 and 3
            var numbering = main.NumberingDefinitionsPart!.Numbering!;
            numbering.RemoveAllChildren();
            numbering.AppendChild(new AbstractNum(
                new Level(new StartNumberingValue { Val = 1 }, new NumberingFormat { Val = NumberFormatValues.Decimal }, new LevelText { Val = "%1." }) { LevelIndex = 0 })
            { AbstractNumberId = 1 });
            numbering.AppendChild(new AbstractNum(
                new Level(new StartNumberingValue { Val = 1 }, new NumberingFormat { Val = NumberFormatValues.Bullet }, new LevelText { Val = "・" },
                    new PreviousParagraphProperties(new Indentation { Left = "420", Hanging = "210" }))
                { LevelIndex = 0 })
            { AbstractNumberId = 2 });
            numbering.AppendChild(new AbstractNum(
                new Level(new StartNumberingValue { Val = 1 }, new NumberingFormat { Val = NumberFormatValues.Bullet }, new LevelText { Val = "●" },
                    new PreviousParagraphProperties(new Indentation { Left = "840", Hanging = "420" }))
                { LevelIndex = 0 })
            { AbstractNumberId = 3 });
            numbering.AppendChild(new NumberingInstance(new AbstractNumId { Val = 1 }) { NumberID = 1 });
            numbering.AppendChild(new NumberingInstance(new AbstractNumId { Val = 2 }) { NumberID = 2 });
            numbering.AppendChild(new NumberingInstance(new AbstractNumId { Val = 3 }) { NumberID = 3 });

            // STR-01: Heading1 -> Heading3
            body.AppendChild(SampleDocumentGenerator.CreateStyledParagraph("Heading1", "親見出し"));
            body.AppendChild(SampleDocumentGenerator.CreateStyledParagraph("Heading3", "階層飛び見出し"));

            // STR-02: Heading2 with auto-numbering + manual "1.1 "
            body.AppendChild(SampleDocumentGenerator.CreateStyledParagraph("Heading2", "1.1 重複番号見出し"));

            // STR-03: Bullet list with fragmented numId
            body.AppendChild(SampleDocumentGenerator.CreateNumberedParagraph("Normal", 2, 0, "箇条書き1"));
            body.AppendChild(SampleDocumentGenerator.CreateNumberedParagraph("Normal", 3, 0, "箇条書き2"));

            // PAR-01: Consecutive empty paragraphs
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("前の段落"));
            body.AppendChild(new Paragraph());
            body.AppendChild(new Paragraph());

            // PAR-02: Soft line break
            body.AppendChild(new Paragraph(
                new ParagraphProperties(new ParagraphStyleId { Val = "Normal" }),
                new Run(new Text("行1"), new Break(), new Text("行2"))));
        });

        var profile = LinterProfile.CreateDefault();
        profile.Rules.Structure.AutoFixHeadingLevelSkip = true;
        profile.Rules.ParagraphCleanup.AutoFixSoftLineBreaks = true;

        var orch = new AnalysisOrchestrator();
        var res = orch.AnalyzeFile(path, profile);

        Assert.Contains(res.Diagnostics, d => d.RuleId == "STR-01");
        Assert.Contains(res.Diagnostics, d => d.RuleId == "STR-02");
        Assert.Contains(res.Diagnostics, d => d.RuleId == "STR-03");
        Assert.Contains(res.Diagnostics, d => d.RuleId == "PAR-01");
        Assert.Contains(res.Diagnostics, d => d.RuleId == "PAR-02");
        Assert.Contains(res.Diagnostics, d => d.RuleId == "PAR-03");

        var outPath = Path.Combine(_tempDir, "str_par_clean.docx");
        var writeRes = orch.ApplyAndWrite(path, res, profile, new OutputOptions { Mode = OutputMode.Clean, OutputPath = outPath });
        Assert.Equal(0, writeRes.ValidationErrorCount);
    }

    [Fact]
    public void SafetyProtection_SkipsMathTocAndPageBreaks()
    {
        var path = CreateDocx("protected.docx", (_, body) =>
        {
            // Math paragraph with leading full-width space
            body.AppendChild(new Paragraph(
                new ParagraphProperties(new ParagraphStyleId { Val = "Normal" }),
                new Run(new Text("　")),
                new MathML.OfficeMath(new MathML.Run(new MathML.Text("x=1")))));

            // TOC paragraph with leading space
            body.AppendChild(new Paragraph(
                new ParagraphProperties(new ParagraphStyleId { Val = "Normal" }),
                new Run(new Text("　")),
                new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
                new Run(new FieldCode(" TOC \\o \"1-3\" ")),
                new Run(new FieldChar { FieldCharType = FieldCharValues.End })));

            // Page break paragraph
            body.AppendChild(new Paragraph(
                new Run(new Text("　")),
                new Run(new Break { Type = BreakValues.Page })));
        });

        var orch = new AnalysisOrchestrator();
        var res = orch.AnalyzeFile(path, LinterProfile.CreateDefault());

        Assert.DoesNotContain(res.Diagnostics, d => d.RuleId == "IND-01");
        Assert.DoesNotContain(res.Diagnostics, d => d.RuleId == "PAR-01");
    }
}
