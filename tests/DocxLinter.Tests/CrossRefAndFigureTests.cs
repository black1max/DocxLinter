using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxLinter.Core.Engine;
using DocxLinter.Core.Models;
using DocxLinter.Core.Services;
using A = DocumentFormat.OpenXml.Drawing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using PIC = DocumentFormat.OpenXml.Drawing.Pictures;
using Vml = DocumentFormat.OpenXml.Vml;
using WPG = DocumentFormat.OpenXml.Office2010.Word.DrawingGroup;
using WPS = DocumentFormat.OpenXml.Office2010.Word.DrawingShape;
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

    private static Paragraph CreateBehindTextAnchorParagraph(
        long cxEmu,
        long cyEmu,
        string name,
        string? textInSamePara = null,
        long verticalOffsetEmu = 0)
    {
        var anchor = new DW.Anchor(
            new DW.SimplePosition { X = 0L, Y = 0L },
            new DW.HorizontalPosition(new DW.PositionOffset("0")) { RelativeFrom = DW.HorizontalRelativePositionValues.Column },
            new DW.VerticalPosition(new DW.PositionOffset(verticalOffsetEmu.ToString())) { RelativeFrom = DW.VerticalRelativePositionValues.Paragraph },
            new DW.Extent { Cx = cxEmu, Cy = cyEmu },
            new DW.EffectExtent { LeftEdge = 0L, TopEdge = 0L, RightEdge = 0L, BottomEdge = 0L },
            new DW.WrapNone(),
            new DW.DocProperties { Id = (uint)Random.Shared.Next(1000, 999999), Name = name },
            new DW.NonVisualGraphicFrameDrawingProperties(new A.GraphicFrameLocks { NoChangeAspect = true }),
            new A.Graphic(
                new A.GraphicData(
                    new PIC.Picture(
                        new PIC.NonVisualPictureProperties(
                            new PIC.NonVisualDrawingProperties { Id = 0U, Name = name },
                            new PIC.NonVisualPictureDrawingProperties()),
                        new PIC.BlipFill(
                            new A.Blip(),
                            new A.Stretch(new A.FillRectangle())),
                        new PIC.ShapeProperties(
                            new A.Transform2D(
                                new A.Offset { X = 0L, Y = 0L },
                                new A.Extents { Cx = cxEmu, Cy = cyEmu }),
                            new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle })))
                { Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture" }))
        {
            DistanceFromTop = 0U,
            DistanceFromBottom = 0U,
            DistanceFromLeft = 0U,
            DistanceFromRight = 0U,
            SimplePos = false,
            RelativeHeight = 251658240U,
            BehindDoc = true,
            Locked = false,
            LayoutInCell = true,
            AllowOverlap = true
        };

        var p = new Paragraph(
            new ParagraphProperties(new ParagraphStyleId { Val = "Normal" }),
            new Run(new Drawing(anchor)));

        if (!string.IsNullOrEmpty(textInSamePara))
        {
            p.AppendChild(new Run(new Text(textInSamePara) { Space = SpaceProcessingModeValues.Preserve }));
        }

        return p;
    }

    [Fact]
    public void Fig01_To_Fig05_FullPipeline_SuppressesUpdateFieldsDialogByDefault_AndHonorsOptIn()
    {
        var path = Path.Combine(_tempDir, "figures.docx");
        using (var doc = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.Document = new Document(new Body());
            SampleDocumentGenerator.AddDefaultStyles(main);
            // Pre-existing <w:updateFields w:val="true"/> in source document must be stripped when option is false
            SettingsHelper.EnableUpdateFieldsOnOpen(main);
            var body = main.Document.Body!;

            body.AppendChild(SampleDocumentGenerator.CreateStyledParagraph("Heading1", "1. 概要"));
            body.AppendChild(SampleDocumentGenerator.CreateDrawingParagraph(3000000L, 2000000L, "Fig1"));
            body.AppendChild(SampleDocumentGenerator.CreateDrawingParagraph(200000L, 200000L, "Icon"));

            body.AppendChild(SampleDocumentGenerator.CreateStyledParagraph("Heading1", "2. 構成"));
            body.AppendChild(SampleDocumentGenerator.CreateDrawingParagraph(3000000L, 2000000L, "Fig2"));
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("図1 システム構成図"));
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("詳細は図1および図99を参照してください。"));

            main.Document.Save();
        }

        var profile = LinterProfile.CreateDefault();
        Assert.False(profile.Options.UpdateFieldsOnOpen);

        var orch = new AnalysisOrchestrator();
        var res = orch.AnalyzeFile(path, profile);

        Assert.Equal(2, res.TotalFigures);
        Assert.Contains(res.Diagnostics, d => d.RuleId == "FIG-01");
        Assert.Contains(res.Diagnostics, d => d.RuleId == "FIG-02");
        Assert.Contains(res.Diagnostics, d => d.RuleId == "FIG-03");
        Assert.Contains(res.Diagnostics, d => d.RuleId == "FIG-04");
        Assert.Contains(res.Diagnostics, d => d.RuleId == "FIG-05");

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

        // Verify UpdateFieldsOnOpen is NOT set (no Word dialog!) and SEQ/REF caches are accurate
        using (var outDoc = WordprocessingDocument.Open(outPath, false))
        {
            var settings = outDoc.MainDocumentPart!.DocumentSettingsPart?.Settings;
            Assert.Null(settings?.GetFirstChild<UpdateFieldsOnOpen>());

            var allFields = outDoc.MainDocumentPart.Document!.Body!
                .Descendants<Paragraph>()
                .SelectMany(FieldBuilder.ParseFields)
                .ToList();

            Assert.Contains(allFields, f => f.FieldType == ParsedFieldType.Seq);
            Assert.Contains(allFields, f => f.FieldType == ParsedFieldType.Ref && f.CachedResult == "図 2-1");
            Assert.Equal(2, outDoc.MainDocumentPart.Document.Body.Descendants<WPG.WordprocessingGroup>().Count());
        }

        // Re-analyzing the cleaned grouped document must emit zero FIG-01/02/04/07 diagnostics (idempotent)
        var reAnalysis = orch.AnalyzeFile(outPath, profile);
        Assert.DoesNotContain(reAnalysis.Diagnostics, d => d.RuleId is "FIG-01" or "FIG-02" or "FIG-04" or "FIG-07");

        // Verify opt-in UpdateFieldsOnOpen = true sets <w:updateFields w:val="true"/>
        profile.Options.UpdateFieldsOnOpen = true;
        var optInOut = Path.Combine(_tempDir, "figures_optin.docx");
        var optInWrite = orch.ApplyAndWrite(path, res, profile, new OutputOptions { Mode = OutputMode.Clean, OutputPath = optInOut });
        Assert.Equal(0, optInWrite.ValidationErrorCount);
        using (var optDoc = WordprocessingDocument.Open(optInOut, false))
        {
            var uf = optDoc.MainDocumentPart!.DocumentSettingsPart?.Settings?.GetFirstChild<UpdateFieldsOnOpen>();
            Assert.NotNull(uf);
            Assert.True(uf.Val?.Value ?? false);
        }
    }

    [Fact]
    public void FieldDisplayCaches_AreSynchronizedWithoutUpdateFields_EvenAfterHeadingPromotion()
    {
        var path = Path.Combine(_tempDir, "cache_sync.docx");
        using (var doc = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.Document = new Document(new Body());
            SampleDocumentGenerator.AddDefaultStyles(main);
            var body = main.Document.Body!;

            // Pseudo-heading that will be promoted to Heading1 when AutoFixPseudoHeadings = true
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("第1章 導入"));
            body.AppendChild(SampleDocumentGenerator.CreateDrawingParagraph(3000000L, 1800000L, "Fig1"));
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("図1 全体像"));
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("第2章 詳細"));
            body.AppendChild(SampleDocumentGenerator.CreateDrawingParagraph(3000000L, 1800000L, "Fig2"));
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("図2 詳細図"));
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("図1と図2を参照。"));

            main.Document.Save();
        }

        var profile = LinterProfile.CreateDefault();
        profile.Rules.StyleCleanup.AutoFixPseudoHeadings = true;

        var orch = new AnalysisOrchestrator();
        var res = orch.AnalyzeFile(path, profile);
        var outPath = Path.Combine(_tempDir, "cache_sync_clean.docx");
        var writeRes = orch.ApplyAndWrite(path, res, profile, new OutputOptions { Mode = OutputMode.Clean, OutputPath = outPath });
        Assert.Equal(0, writeRes.ValidationErrorCount);

        using var outDoc = WordprocessingDocument.Open(outPath, false);
        Assert.Null(outDoc.MainDocumentPart!.DocumentSettingsPart?.Settings?.GetFirstChild<UpdateFieldsOnOpen>());
        var refText = OpenXmlHelpers.GetParagraphPlainText(outDoc.MainDocumentPart.Document!.Body!.Elements<Paragraph>().Last());
        Assert.Equal("図 1-1と図 2-1を参照。", refText);
    }

    [Fact]
    public void BehindTextFigure_WithoutSpacers_Fig06_ConvertsWrapNoneToTopAndBottom_WithZeroXmlErrors()
    {
        var path = Path.Combine(_tempDir, "behind_no_spacers.docx");
        using (var doc = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.Document = new Document(new Body());
            SampleDocumentGenerator.AddDefaultStyles(main);
            var body = main.Document.Body!;

            body.AppendChild(SampleDocumentGenerator.CreateStyledParagraph("Heading1", "1. 背面図テスト"));
            body.AppendChild(CreateBehindTextAnchorParagraph(3000000L, 2286000L, "BehindFig1", "同じ段落にある本文テキストです。"));
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("直後に続く本文段落です。"));

            main.Document.Save();
        }

        var profile = LinterProfile.CreateDefault();
        profile.Rules.Figures.GroupFigureWithCaption = false;
        var orch = new AnalysisOrchestrator();
        var res = orch.AnalyzeFile(path, profile);

        Assert.Contains(res.Diagnostics, d => d.RuleId == "FIG-06");
        Assert.Contains(res.Diagnostics, d => d.RuleId == "FIG-01");

        // Clean mode
        var cleanOut = Path.Combine(_tempDir, "behind_clean.docx");
        var cleanWrite = orch.ApplyAndWrite(path, res, profile, new OutputOptions { Mode = OutputMode.Clean, OutputPath = cleanOut });
        Assert.True(cleanWrite.ValidationErrorCount == 0, string.Join("\n", cleanWrite.ValidationErrors));

        using (var outDoc = WordprocessingDocument.Open(cleanOut, false))
        {
            var body = outDoc.MainDocumentPart!.Document!.Body!;
            Assert.Empty(body.Descendants<DW.WrapNone>());
            Assert.NotEmpty(body.Descendants<DW.Inline>());

            // Floating figure was extracted into its own centered inline paragraph; original body text remains uncentered
            var paras = body.Elements<Paragraph>().ToList();
            var textPara = paras.First(p => OpenXmlHelpers.GetParagraphPlainText(p).Contains("同じ段落にある本文テキスト"));
            Assert.NotEqual(JustificationValues.Center, textPara.ParagraphProperties?.Justification?.Val?.Value);
            Assert.Empty(textPara.Descendants<Drawing>());

            var errs = new OpenXmlValidator(FileFormatVersions.Office2019).Validate(outDoc).ToList();
            Assert.Empty(errs);
        }

        // TrackChanges mode
        var trackOut = Path.Combine(_tempDir, "behind_tracked.docx");
        var trackWrite = orch.ApplyAndWrite(path, res, profile, new OutputOptions { Mode = OutputMode.TrackChanges, OutputPath = trackOut });
        Assert.True(trackWrite.ValidationErrorCount == 0, string.Join("\n", trackWrite.ValidationErrors));
    }

    [Fact]
    public void BehindTextFigure_WithSpacerEmptyParagraphs_PreservesSpacersAndPlacesCaptionBelowFigure()
    {
        var path = Path.Combine(_tempDir, "behind_with_spacers.docx");
        using (var doc = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.Document = new Document(new Body());
            SampleDocumentGenerator.AddDefaultStyles(main);
            var body = main.Document.Body!;

            body.AppendChild(SampleDocumentGenerator.CreateStyledParagraph("Heading1", "1. スペーサー保護"));
            // 180pt tall behind-text figure
            body.AppendChild(CreateBehindTextAnchorParagraph(3000000L, 2286000L, "BehindSpaced"));
            // 10 empty spacer paragraphs providing ~142pt+ clearance (>= 65% of 180pt)
            for (int k = 0; k < 10; k++)
                body.AppendChild(new Paragraph());
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("図1 背面図のキャプション"));
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("図の下に続く本文段落です。"));

            main.Document.Save();
        }

        var profile = LinterProfile.CreateDefault();
        profile.Rules.Figures.GroupFigureWithCaption = false;
        var orch = new AnalysisOrchestrator();
        var res = orch.AnalyzeFile(path, profile);

        // Spacers in the figure zone must NOT be flagged by PAR-01
        Assert.DoesNotContain(res.Diagnostics, d => d.RuleId == "PAR-01");
        // Existing manual caption below the spacers must be found by FIG-02 (and FIG-01 must NOT fire)
        Assert.DoesNotContain(res.Diagnostics, d => d.RuleId == "FIG-01");
        Assert.Contains(res.Diagnostics, d => d.RuleId == "FIG-02");
        Assert.DoesNotContain(res.Diagnostics, d => d.RuleId == "FIG-06");

        var cleanOut = Path.Combine(_tempDir, "behind_spaced_clean.docx");
        var writeRes = orch.ApplyAndWrite(path, res, profile, new OutputOptions { Mode = OutputMode.Clean, OutputPath = cleanOut });
        Assert.Equal(0, writeRes.ValidationErrorCount);

        using var outDoc = WordprocessingDocument.Open(cleanOut, false);
        var paras = outDoc.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().ToList();
        // 1 heading + 1 fig + 10 spacers + 1 caption + 1 body = 14 paragraphs preserved
        Assert.Equal(14, paras.Count);
        Assert.Contains("図 1-1", OpenXmlHelpers.GetParagraphPlainText(paras[12]));
    }

    [Fact]
    public void FullPageBackgroundBehindText_IsExcludedFromFigureCaptioningAndWrapConversion()
    {
        var path = Path.Combine(_tempDir, "full_bg.docx");
        using (var doc = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.Document = new Document(new Body());
            SampleDocumentGenerator.AddDefaultStyles(main);
            var body = main.Document.Body!;

            // 500pt x 700pt full-page background image (behindDoc="1")
            body.AppendChild(CreateBehindTextAnchorParagraph(500 * 12700L, 700 * 12700L, "PageBackground"));
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("背景画像の上に配置された本文テキストです。"));
            main.Document.Save();
        }

        var profile = LinterProfile.CreateDefault();
        profile.Rules.Figures.GroupFigureWithCaption = false;
        var orch = new AnalysisOrchestrator();
        var res = orch.AnalyzeFile(path, profile);

        Assert.Equal(0, res.TotalFigures);
        Assert.DoesNotContain(res.Diagnostics, d => d.RuleId == "FIG-01");
        Assert.DoesNotContain(res.Diagnostics, d => d.RuleId == "FIG-06");
    }

    private static Paragraph CreateSquareWrapAnchorParagraph(
        long cxEmu,
        long cyEmu,
        string name,
        string? textInSamePara = null)
    {
        var anchor = new DW.Anchor(
            new DW.SimplePosition { X = 0L, Y = 0L },
            new DW.HorizontalPosition(new DW.PositionOffset("0")) { RelativeFrom = DW.HorizontalRelativePositionValues.Column },
            new DW.VerticalPosition(new DW.PositionOffset("0")) { RelativeFrom = DW.VerticalRelativePositionValues.Paragraph },
            new DW.Extent { Cx = cxEmu, Cy = cyEmu },
            new DW.EffectExtent { LeftEdge = 0L, TopEdge = 0L, RightEdge = 0L, BottomEdge = 0L },
            new DW.WrapSquare { WrapText = DW.WrapTextValues.BothSides },
            new DW.DocProperties { Id = (uint)Random.Shared.Next(1000, 999999), Name = name },
            new DW.NonVisualGraphicFrameDrawingProperties(new A.GraphicFrameLocks { NoChangeAspect = true }),
            new A.Graphic(
                new A.GraphicData(
                    new PIC.Picture(
                        new PIC.NonVisualPictureProperties(
                            new PIC.NonVisualDrawingProperties { Id = 0U, Name = name },
                            new PIC.NonVisualPictureDrawingProperties()),
                        new PIC.BlipFill(
                            new A.Blip(),
                            new A.Stretch(new A.FillRectangle())),
                        new PIC.ShapeProperties(
                            new A.Transform2D(
                                new A.Offset { X = 0L, Y = 0L },
                                new A.Extents { Cx = cxEmu, Cy = cyEmu }),
                            new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle })))
                { Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture" }))
        {
            DistanceFromTop = 0U,
            DistanceFromBottom = 0U,
            DistanceFromLeft = 0U,
            DistanceFromRight = 0U,
            SimplePos = false,
            RelativeHeight = 251658240U,
            BehindDoc = false,
            Locked = false,
            LayoutInCell = true,
            AllowOverlap = true
        };

        var p = new Paragraph(
            new ParagraphProperties(new ParagraphStyleId { Val = "Normal" }),
            new Run(new Drawing(anchor)));

        if (!string.IsNullOrEmpty(textInSamePara))
            p.AppendChild(new Run(new Text(textInSamePara) { Space = SpaceProcessingModeValues.Preserve }));

        return p;
    }

    [Fact]
    public void InlineFigure_WithExactLineSpacingInStyle_Fig06_ConvertsLineRuleToAuto()
    {
        var path = Path.Combine(_tempDir, "inline_exact.docx");
        using (var doc = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.Document = new Document(new Body());
            SampleDocumentGenerator.AddDefaultStyles(main);
            var normal = main.StyleDefinitionsPart!.Styles!.Elements<Style>().First(s => s.StyleId == "Normal");
            normal.StyleParagraphProperties = new StyleParagraphProperties(
                new SpacingBetweenLines { Line = "360", LineRule = LineSpacingRuleValues.Exact });

            var body = main.Document.Body!;
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("前の本文段落です。"));
            body.AppendChild(SampleDocumentGenerator.CreateDrawingParagraph(3000000L, 1800000L, "InlineTall"));
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("図1 行内図"));
            main.Document.Save();
        }

        var profile = LinterProfile.CreateDefault();
        profile.Rules.Figures.GroupFigureWithCaption = false;
        var orch = new AnalysisOrchestrator();
        var res = orch.AnalyzeFile(path, profile);

        Assert.Contains(res.Diagnostics, d => d.RuleId == "FIG-06" && d.Fix?.Kind == FixKind.FixInlineFigureExactLineSpacing);

        var cleanOut = Path.Combine(_tempDir, "inline_exact_clean.docx");
        var writeRes = orch.ApplyAndWrite(path, res, profile, new OutputOptions { Mode = OutputMode.Clean, OutputPath = cleanOut });
        Assert.Equal(0, writeRes.ValidationErrorCount);

        using (var outDoc = WordprocessingDocument.Open(cleanOut, false))
        {
            var figPara = outDoc.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().ElementAt(1);
            Assert.Equal(LineSpacingRuleValues.Auto, figPara.ParagraphProperties?.SpacingBetweenLines?.LineRule?.Value);
            Assert.Equal("240", figPara.ParagraphProperties?.SpacingBetweenLines?.Line?.Value);
        }

        var trackOut = Path.Combine(_tempDir, "inline_exact_tracked.docx");
        var trackRes = orch.ApplyAndWrite(path, res, profile, new OutputOptions { Mode = OutputMode.TrackChanges, OutputPath = trackOut });
        Assert.Equal(0, trackRes.ValidationErrorCount);
    }

    [Fact]
    public void SquareWrappedFloatingFigure_PreservesClearanceSpacers_AndPlacesCaptionBelowWrappedBlock()
    {
        var path = Path.Combine(_tempDir, "square_wrap.docx");
        using (var doc = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.Document = new Document(new Body());
            SampleDocumentGenerator.AddDefaultStyles(main);
            var body = main.Document.Body!;

            body.AppendChild(SampleDocumentGenerator.CreateStyledParagraph("Heading1", "1. 四角折り返し"));
            // 180pt tall Square-wrapped figure with short wrapped body text
            body.AppendChild(CreateSquareWrapAnchorParagraph(2500000L, 2286000L, "SquareFig", "図の横に回り込む短い本文です。"));
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("回り込み2行目の本文です。"));
            // Two empty paragraphs clearing the bottom of the float must be protected from PAR-01
            body.AppendChild(new Paragraph());
            body.AppendChild(new Paragraph());
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("図の下に続く次の段落です。"));

            main.Document.Save();
        }

        var profile = LinterProfile.CreateDefault();
        profile.Rules.Figures.GroupFigureWithCaption = false;
        var orch = new AnalysisOrchestrator();
        var res = orch.AnalyzeFile(path, profile);

        Assert.DoesNotContain(res.Diagnostics, d => d.RuleId == "PAR-01");
        Assert.DoesNotContain(res.Diagnostics, d => d.RuleId == "FIG-06");
        Assert.Contains(res.Diagnostics, d => d.RuleId == "FIG-01");

        var cleanOut = Path.Combine(_tempDir, "square_wrap_clean.docx");
        var writeRes = orch.ApplyAndWrite(path, res, profile, new OutputOptions { Mode = OutputMode.Clean, OutputPath = cleanOut });
        Assert.True(writeRes.ValidationErrorCount == 0, string.Join("\n", writeRes.ValidationErrors));

        using var outDoc = WordprocessingDocument.Open(cleanOut, false);
        var paras = outDoc.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().ToList();
        Assert.Contains(paras, p => p.Descendants<Break>().Any(b => b.Clear?.Value == BreakTextRestartLocationValues.All));
        var captionIdx = paras.FindIndex(p => OpenXmlHelpers.GetParagraphPlainText(p).Contains("図 1-1"));
        Assert.True(captionIdx >= 3, $"Caption should be placed after wrapped block, actual idx={captionIdx}");
    }

    [Fact]
    public void TableWithExactRowHeightAndLargeFigure_Tbl04_ChangesHeightRuleToAtLeast_WithZeroXmlErrors()
    {
        var path = Path.Combine(_tempDir, "table_exact_row.docx");
        using (var doc = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.Document = new Document(new Body());
            SampleDocumentGenerator.AddDefaultStyles(main);
            var body = main.Document.Body!;

            body.AppendChild(SampleDocumentGenerator.CreateStyledParagraph("Heading1", "1. 表内図テスト"));
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("表1 図入り一覧"));

            var tbl = new Table(new TableGrid(new GridColumn { Width = "4000" }, new GridColumn { Width = "4000" }));
            var headerRow = new TableRow(
                new TableCell(new Paragraph(new Run(new Text("図")))),
                new TableCell(new Paragraph(new Run(new Text("説明")))));
            var figRow = new TableRow(
                new TableRowProperties(new TableRowHeight { Val = 400U, HeightType = HeightRuleValues.Exact }),
                new TableCell(SampleDocumentGenerator.CreateDrawingParagraph(1800000L, 1524000L, "CellFig")),
                new TableCell(new Paragraph(new Run(new Text("120ptの図を含むセル")))));
            tbl.AppendChild(headerRow);
            tbl.AppendChild(figRow);
            body.AppendChild(tbl);

            main.Document.Save();
        }

        var profile = LinterProfile.CreateDefault();
        profile.Rules.Figures.GroupFigureWithCaption = false;
        var orch = new AnalysisOrchestrator();
        var res = orch.AnalyzeFile(path, profile);

        Assert.Contains(res.Diagnostics, d => d.RuleId == "TBL-04" && d.Message.Contains("高さ固定解除"));

        var cleanOut = Path.Combine(_tempDir, "table_exact_row_clean.docx");
        var writeRes = orch.ApplyAndWrite(path, res, profile, new OutputOptions { Mode = OutputMode.Clean, OutputPath = cleanOut });
        Assert.True(writeRes.ValidationErrorCount == 0, string.Join("\n", writeRes.ValidationErrors));

        using var outDoc = WordprocessingDocument.Open(cleanOut, false);
        var tblOut = outDoc.MainDocumentPart!.Document!.Body!.Elements<Table>().First();
        var row2 = tblOut.Elements<TableRow>().ElementAt(1);
        Assert.Equal(HeightRuleValues.AtLeast, row2.TableRowProperties?.GetFirstChild<TableRowHeight>()?.HeightType?.Value);
    }

    [Fact]
    public void Fig07_GroupsExistingSeparateSeqCaptionWithFigure_InCleanAndTrackChanges_WithZeroXmlErrors()
    {
        var path = Path.Combine(_tempDir, "fig07_group.docx");
        using (var doc = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.Document = new Document(new Body());
            SampleDocumentGenerator.AddDefaultStyles(main);
            var body = main.Document.Body!;

            body.AppendChild(SampleDocumentGenerator.CreateStyledParagraph("Heading1", "1. グループ化検証"));
            body.AppendChild(SampleDocumentGenerator.CreateDrawingParagraph(2800000L, 1800000L, "InlineFig"));

            // Existing separate SEQ caption with bookmark
            var capP = new Paragraph(new ParagraphProperties(
                new ParagraphStyleId { Val = "Caption" },
                new Justification { Val = JustificationValues.Center }));
            capP.AppendChild(new BookmarkStart { Name = "_RefExisting001", Id = "1" });
            capP.AppendChild(new Run(new Text("図 ") { Space = SpaceProcessingModeValues.Preserve }));
            foreach (var r in FieldBuilder.CreateComplexFieldRuns("STYLEREF 1 \\s", "1")) capP.AppendChild(r);
            capP.AppendChild(new Run(new Text("-") { Space = SpaceProcessingModeValues.Preserve }));
            foreach (var r in FieldBuilder.CreateComplexFieldRuns("SEQ 図 \\* ARABIC \\s 1", "1")) capP.AppendChild(r);
            capP.AppendChild(new BookmarkEnd { Id = "1" });
            capP.AppendChild(new Run(new Text(" 既存図番") { Space = SpaceProcessingModeValues.Preserve }));
            body.AppendChild(capP);

            var refP = new Paragraph(new ParagraphProperties(new ParagraphStyleId { Val = "Normal" }));
            refP.AppendChild(new Run(new Text("詳細は") { Space = SpaceProcessingModeValues.Preserve }));
            foreach (var r in FieldBuilder.CreateComplexFieldRuns("REF _RefExisting001 \\h", "図 1-1")) refP.AppendChild(r);
            refP.AppendChild(new Run(new Text("を参照。") { Space = SpaceProcessingModeValues.Preserve }));
            body.AppendChild(refP);

            main.Document.Save();
        }

        var profile = LinterProfile.CreateDefault();
        var orch = new AnalysisOrchestrator();
        var res = orch.AnalyzeFile(path, profile);

        Assert.Contains(res.Diagnostics, d => d.RuleId == "FIG-07");
        Assert.DoesNotContain(res.Diagnostics, d => d.RuleId == "FIG-01");
        Assert.DoesNotContain(res.Diagnostics, d => d.RuleId == "FIG-02");

        // Clean mode
        var cleanOut = Path.Combine(_tempDir, "fig07_clean.docx");
        var cleanWrite = orch.ApplyAndWrite(path, res, profile, new OutputOptions { Mode = OutputMode.Clean, OutputPath = cleanOut });
        Assert.True(cleanWrite.ValidationErrorCount == 0, string.Join("\n", cleanWrite.ValidationErrors));

        using (var outDoc = WordprocessingDocument.Open(cleanOut, false))
        {
            var body = outDoc.MainDocumentPart!.Document!.Body!;
            Assert.Single(body.Descendants<WPG.WordprocessingGroup>());
            Assert.True(FigureGroupBuilder.TryFindGroupedCaptionParagraph(body.Elements<Paragraph>().ElementAt(1), out var groupedCap));
            Assert.Contains("図 1-1 既存図番", OpenXmlHelpers.GetParagraphPlainText(groupedCap!));
            // External separate caption paragraph was removed
            Assert.Equal(3, body.Elements<Paragraph>().Count());
        }

        // Re-analysis must be completely clean
        var after = orch.AnalyzeFile(cleanOut, profile);
        Assert.DoesNotContain(after.Diagnostics, d => d.RuleId is "FIG-01" or "FIG-02" or "FIG-04" or "FIG-07");

        // TrackChanges mode
        var trackOut = Path.Combine(_tempDir, "fig07_tracked.docx");
        var trackWrite = orch.ApplyAndWrite(path, res, profile, new OutputOptions { Mode = OutputMode.TrackChanges, OutputPath = trackOut });
        Assert.True(trackWrite.ValidationErrorCount == 0, string.Join("\n", trackWrite.ValidationErrors));

        // TrackChanges mode on already-grouped document -> CommentsOnly
        var commentOut = Path.Combine(_tempDir, "fig07_commented.docx");
        var commentWrite = orch.ApplyAndWrite(cleanOut, after, profile, new OutputOptions { Mode = OutputMode.CommentsOnly, OutputPath = commentOut });
        Assert.True(commentWrite.ValidationErrorCount == 0, string.Join("\n", commentWrite.ValidationErrors));
    }

    [Fact]
    public void FrontOfTextFigure_WithBodyTextAndPartialSpacers_ExtractsToInlineAndNeverHidesText()
    {
        var path = Path.Combine(_tempDir, "front_of_text.docx");
        using (var doc = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.Document = new Document(new Body());
            SampleDocumentGenerator.AddDefaultStyles(main);
            var body = main.Document.Body!;

            body.AppendChild(SampleDocumentGenerator.CreateStyledParagraph("Heading1", "1. 前面レイアウト検証"));

            // Front-of-text (behindDoc="0", wrapNone) inside a body-text paragraph with partial empty lines
            var frontPara = CreateBehindTextAnchorParagraph(3000000L, 2000000L, "FrontFig1", "前面図に隠れていた本文テキストです。");
            frontPara.Descendants<DW.Anchor>().First().BehindDoc = false;
            body.AppendChild(frontPara);
            body.AppendChild(new Paragraph());
            body.AppendChild(new Paragraph());

            // Wide front-of-text strip (300pt x 30pt, <50pt height)
            var stripPara = CreateBehindTextAnchorParagraph(300 * 12700L, 30 * 12700L, "FrontStrip");
            stripPara.Descendants<DW.Anchor>().First().BehindDoc = false;
            body.AppendChild(stripPara);
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("直後の本文テキストです。"));

            main.Document.Save();
        }

        var profile = LinterProfile.CreateDefault();
        var orch = new AnalysisOrchestrator();
        var res = orch.AnalyzeFile(path, profile);

        Assert.Equal(2, res.Diagnostics.Count(d => d.RuleId == "FIG-06"));

        var cleanOut = Path.Combine(_tempDir, "front_of_text_clean.docx");
        var writeRes = orch.ApplyAndWrite(path, res, profile, new OutputOptions { Mode = OutputMode.Clean, OutputPath = cleanOut });
        Assert.True(writeRes.ValidationErrorCount == 0, string.Join("\n", writeRes.ValidationErrors));

        using var outDoc = WordprocessingDocument.Open(cleanOut, false);
        var bodyOut = outDoc.MainDocumentPart!.Document!.Body!;
        Assert.Empty(bodyOut.Descendants<DW.Anchor>());
        Assert.Empty(bodyOut.Descendants<DW.WrapNone>());
        Assert.Equal(2, bodyOut.Descendants<DW.Inline>().Count());
        Assert.Single(bodyOut.Descendants<WPG.WordprocessingGroup>());
    }

    [Fact]
    public void OversizedAndFloatingFiguresNearFooter_ScaleToFitBodyAndConvertToInline_PreventingFooterOverlap()
    {
        var path = Path.Combine(_tempDir, "footer_overflow.docx");
        using (var doc = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.Document = new Document(new Body());
            SampleDocumentGenerator.AddDefaultStyles(main);

            var footerPart = main.AddNewPart<FooterPart>();
            footerPart.Footer = new Footer(
                new Paragraph(new Run(new Text("フッター1行目"))),
                new Paragraph(new Run(new Text("フッター2行目"))),
                new Paragraph(new Run(new Text("フッター3行目"))));
            var footerRefId = main.GetIdOfPart(footerPart);

            var body = main.Document.Body!;
            body.AppendChild(SampleDocumentGenerator.CreateStyledParagraph("Heading1", "1. フッター重なり検証"));

            // 1. Oversized figure (400pt x 720pt) that would overlap footer unless scaled down
            body.AppendChild(SampleDocumentGenerator.CreateDrawingParagraph(400 * 12700L, 720 * 12700L, "OversizedFig"));

            // 2. WrapTopBottom floating figure anchored near bottom of page (Y = 700pt relative to Page)
            var anchor = new DW.Anchor(
                new DW.SimplePosition { X = 0L, Y = 0L },
                new DW.HorizontalPosition(new DW.PositionOffset("0")) { RelativeFrom = DW.HorizontalRelativePositionValues.Column },
                new DW.VerticalPosition(new DW.PositionOffset((700 * 12700L).ToString())) { RelativeFrom = DW.VerticalRelativePositionValues.Page },
                new DW.Extent { Cx = 300 * 12700L, Cy = 180 * 12700L },
                new DW.EffectExtent { LeftEdge = 0L, TopEdge = 0L, RightEdge = 0L, BottomEdge = 0L },
                new DW.WrapTopBottom(),
                new DW.DocProperties { Id = 55U, Name = "TopBottomFig" },
                new DW.NonVisualGraphicFrameDrawingProperties(new A.GraphicFrameLocks { NoChangeAspect = true }),
                new A.Graphic(
                    new A.GraphicData(
                        new PIC.Picture(
                            new PIC.NonVisualPictureProperties(
                                new PIC.NonVisualDrawingProperties { Id = 56U, Name = "TopBottomFig" },
                                new PIC.NonVisualPictureDrawingProperties()),
                            new PIC.BlipFill(new A.Blip(), new A.Stretch(new A.FillRectangle())),
                            new PIC.ShapeProperties(
                                new A.Transform2D(new A.Offset { X = 0L, Y = 0L }, new A.Extents { Cx = 300 * 12700L, Cy = 180 * 12700L }),
                                new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle })))
                    { Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture" }))
            {
                DistanceFromTop = 0U,
                DistanceFromBottom = 0U,
                DistanceFromLeft = 0U,
                DistanceFromRight = 0U,
                SimplePos = false,
                RelativeHeight = 251658240U,
                BehindDoc = false,
                Locked = false,
                LayoutInCell = true,
                AllowOverlap = false
            };
            body.AppendChild(new Paragraph(new ParagraphProperties(new ParagraphStyleId { Val = "Normal" }), new Run(new Drawing(anchor))));

            body.AppendChild(new SectionProperties(
                new FooterReference { Type = HeaderFooterValues.Default, Id = footerRefId },
                new PageSize { Width = 11906U, Height = 16838U },
                new PageMargin { Top = 1985, Bottom = 1701, Left = 1701U, Right = 1701U, Footer = 992U }));

            main.Document.Save();
        }

        var profile = LinterProfile.CreateDefault();
        var orch = new AnalysisOrchestrator();
        var res = orch.AnalyzeFile(path, profile);

        Assert.Equal(2, res.Diagnostics.Count(d => d.RuleId == "FIG-06"));

        var cleanOut = Path.Combine(_tempDir, "footer_overflow_clean.docx");
        var writeRes = orch.ApplyAndWrite(path, res, profile, new OutputOptions { Mode = OutputMode.Clean, OutputPath = cleanOut });
        Assert.True(writeRes.ValidationErrorCount == 0, string.Join("\n", writeRes.ValidationErrors));

        using var outDoc = WordprocessingDocument.Open(cleanOut, false);
        var metrics = OpenXmlHelpers.ResolveSectionPageMetrics(outDoc.MainDocumentPart);
        var outBody = outDoc.MainDocumentPart!.Document!.Body!;

        // Both figures are now inline grouped drawings fitting strictly within MaxBodyHeightEmu
        Assert.Empty(outBody.Descendants<DW.Anchor>());
        var inlines = outBody.Descendants<DW.Inline>().ToList();
        Assert.Equal(2, inlines.Count);
        Assert.All(inlines, inl => Assert.True(inl.Extent!.Cy!.Value <= metrics.MaxBodyHeightEmu,
            $"Expected Cy <= {metrics.MaxBodyHeightEmu}, actual {inl.Extent.Cy.Value}"));
    }

    [Fact]
    public void GroupedPicture_UsesWordNativeDirectPicInWgp_WithCnvPr_ZeroSpacingAndOverflowSafeCaption()
    {
        var path = Path.Combine(_tempDir, "native_wgp.docx");
        using (var doc = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.Document = new Document(new Body());
            SampleDocumentGenerator.AddDefaultStyles(main);
            var body = main.Document.Body!;

            body.AppendChild(SampleDocumentGenerator.CreateStyledParagraph("Heading1", "1. グループ構造検証"));
            body.AppendChild(SampleDocumentGenerator.CreateDrawingParagraph(320 * 12700L, 180 * 12700L, "NativePic"));
            main.Document.Save();
        }

        var profile = LinterProfile.CreateDefault();
        var orch = new AnalysisOrchestrator();
        var res = orch.AnalyzeFile(path, profile);

        var cleanOut = Path.Combine(_tempDir, "native_wgp_clean.docx");
        var writeRes = orch.ApplyAndWrite(path, res, profile, new OutputOptions { Mode = OutputMode.Clean, OutputPath = cleanOut });
        Assert.True(writeRes.ValidationErrorCount == 0, string.Join("\n", writeRes.ValidationErrors));

        using var outDoc = WordprocessingDocument.Open(cleanOut, false);
        var wgp = outDoc.MainDocumentPart!.Document!.Body!.Descendants<WPG.WordprocessingGroup>().Single();
        Assert.NotNull(wgp.NonVisualDrawingProperties);
        Assert.Single(wgp.Elements<PIC.Picture>());
        Assert.Empty(wgp.Elements<WPG.GraphicFrame>());

        var capShape = wgp.Elements<WPS.WordprocessingShape>().Single();
        var bodyPr = capShape.GetFirstChild<WPS.TextBodyProperties>()!;
        Assert.Equal(A.TextVerticalOverflowValues.Overflow, bodyPr.VerticalOverflow?.Value);

        var capPara = capShape.GetFirstChild<WPS.TextBoxInfo2>()!.GetFirstChild<TextBoxContent>()!.GetFirstChild<Paragraph>()!;
        var spacing = capPara.ParagraphProperties!.SpacingBetweenLines!;
        Assert.Equal("0", spacing.Before?.Value);
        Assert.Equal("0", spacing.After?.Value);
    }

    [Fact]
    public void MultipleFiguresInSingleParagraph_AreSplitAndEachReceivesOwnGroupedCaption()
    {
        var path = Path.Combine(_tempDir, "multi_fig_para.docx");
        using (var doc = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.Document = new Document(new Body());
            SampleDocumentGenerator.AddDefaultStyles(main);
            var body = main.Document.Body!;

            body.AppendChild(SampleDocumentGenerator.CreateStyledParagraph("Heading1", "1. 複数図分割"));
            var p1 = SampleDocumentGenerator.CreateDrawingParagraph(260 * 12700L, 150 * 12700L, "MultiA");
            var d2 = SampleDocumentGenerator.CreateDrawingParagraph(260 * 12700L, 150 * 12700L, "MultiB").Descendants<Drawing>().First();
            p1.AppendChild(new Run(new Break()));
            p1.AppendChild(new Run((Drawing)d2.CloneNode(true)));
            body.AppendChild(p1);
            main.Document.Save();
        }

        var profile = LinterProfile.CreateDefault();
        var orch = new AnalysisOrchestrator();
        var res = orch.AnalyzeFile(path, profile);

        Assert.Equal(2, res.TotalFigures);
        Assert.Equal(2, res.Diagnostics.Count(d => d.RuleId == "FIG-01"));

        var cleanOut = Path.Combine(_tempDir, "multi_fig_para_clean.docx");
        var writeRes = orch.ApplyAndWrite(path, res, profile, new OutputOptions { Mode = OutputMode.Clean, OutputPath = cleanOut });
        Assert.True(writeRes.ValidationErrorCount == 0, string.Join("\n", writeRes.ValidationErrors));

        using var outDoc = WordprocessingDocument.Open(cleanOut, false);
        var groups = outDoc.MainDocumentPart!.Document!.Body!.Descendants<WPG.WordprocessingGroup>().ToList();
        Assert.Equal(2, groups.Count);
        var capTexts = groups.Select(g => OpenXmlHelpers.GetParagraphPlainText(
            g.Descendants<TextBoxContent>().First().GetFirstChild<Paragraph>()!)).ToList();
        Assert.Contains(capTexts, t => t.Contains("図 1-1"));
        Assert.Contains(capTexts, t => t.Contains("図 1-2"));
    }

    [Fact]
    public void UserGroupedDiagramWithInternalLabels_IsNotMistakenForCaptioned_AndReceivesCaption()
    {
        var path = Path.Combine(_tempDir, "diagram_labels.docx");
        using (var doc = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.Document = new Document(new Body());
            SampleDocumentGenerator.AddDefaultStyles(main);
            var body = main.Document.Body!;

            body.AppendChild(SampleDocumentGenerator.CreateStyledParagraph("Heading1", "1. ユーザー作成図グループ"));

            var innerWspBox = new WPS.WordprocessingShape(
                new WPS.NonVisualDrawingProperties { Id = 201U, Name = "ServerBox" },
                new WPS.NonVisualDrawingShapeProperties { TextBox = true },
                new WPS.ShapeProperties(
                    new A.Transform2D(new A.Offset { X = 0L, Y = 0L }, new A.Extents { Cx = 1800000L, Cy = 900000L }),
                    new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle }),
                new WPS.TextBoxInfo2(new TextBoxContent(new Paragraph(new Run(new Text("Webサーバー"))))) { Id = 1 },
                new WPS.TextBodyProperties { Wrap = A.TextWrappingValues.Square });

            var diagramWgp = new WPG.WordprocessingGroup(
                new WPG.NonVisualDrawingProperties { Id = 200U, Name = "Diagram200" },
                new WPG.NonVisualGroupDrawingShapeProperties(),
                new WPG.GroupShapeProperties(
                    new A.TransformGroup(
                        new A.Offset { X = 0L, Y = 0L },
                        new A.Extents { Cx = 2400000L, Cy = 1200000L },
                        new A.ChildOffset { X = 0L, Y = 0L },
                        new A.ChildExtents { Cx = 2400000L, Cy = 1200000L })),
                innerWspBox);

            var inline = new DW.Inline(
                new DW.Extent { Cx = 2400000L, Cy = 1200000L },
                new DW.EffectExtent { LeftEdge = 0L, TopEdge = 0L, RightEdge = 0L, BottomEdge = 0L },
                new DW.DocProperties { Id = 202U, Name = "DiagramDoc" },
                new DW.NonVisualGraphicFrameDrawingProperties(),
                new A.Graphic(new A.GraphicData(diagramWgp) { Uri = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" }));

            body.AppendChild(new Paragraph(new Run(new Drawing(inline))));
            main.Document.Save();
        }

        var profile = LinterProfile.CreateDefault();
        var orch = new AnalysisOrchestrator();
        var res = orch.AnalyzeFile(path, profile);

        Assert.Single(res.Diagnostics, d => d.RuleId == "FIG-01");

        var cleanOut = Path.Combine(_tempDir, "diagram_labels_clean.docx");
        var writeRes = orch.ApplyAndWrite(path, res, profile, new OutputOptions { Mode = OutputMode.Clean, OutputPath = cleanOut });
        Assert.True(writeRes.ValidationErrorCount == 0, string.Join("\n", writeRes.ValidationErrors));

        using var outDoc = WordprocessingDocument.Open(cleanOut, false);
        var outerPara = outDoc.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().ElementAt(1);
        Assert.True(FigureGroupBuilder.TryFindGroupedCaptionParagraph(outerPara, out var capPara));
        Assert.Contains("図 1-1", OpenXmlHelpers.GetParagraphPlainText(capPara!));
        Assert.Contains("Webサーバー", string.Join(" ", outerPara.Descendants<Text>().Select(t => t.Text)));
    }

    [Fact]
    public void BodySentenceStartingWithFigureNumber_IsNotMistakenForCaption_FigureGetsCaption()
    {
        var path = Path.Combine(_tempDir, "body_fig_sentence.docx");
        using (var doc = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.Document = new Document(new Body());
            SampleDocumentGenerator.AddDefaultStyles(main);
            var body = main.Document.Body!;

            body.AppendChild(SampleDocumentGenerator.CreateStyledParagraph("Heading1", "1. 本文誤認防止"));
            body.AppendChild(SampleDocumentGenerator.CreateDrawingParagraph(260 * 12700L, 140 * 12700L, "NoCapFig"));
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("図 1 はシステム全体の構成を示している。"));
            main.Document.Save();
        }

        var profile = LinterProfile.CreateDefault();
        var orch = new AnalysisOrchestrator();
        var res = orch.AnalyzeFile(path, profile);

        Assert.Contains(res.Diagnostics, d => d.RuleId == "FIG-01");
        Assert.DoesNotContain(res.Diagnostics, d => d.RuleId == "FIG-02");

        var cleanOut = Path.Combine(_tempDir, "body_fig_sentence_clean.docx");
        var writeRes = orch.ApplyAndWrite(path, res, profile, new OutputOptions { Mode = OutputMode.Clean, OutputPath = cleanOut });
        Assert.True(writeRes.ValidationErrorCount == 0, string.Join("\n", writeRes.ValidationErrors));

        using var outDoc = WordprocessingDocument.Open(cleanOut, false);
        var outBody = outDoc.MainDocumentPart!.Document!.Body!;
        Assert.Contains("はシステム全体の構成を示している。", OpenXmlHelpers.GetParagraphPlainText(outBody.Elements<Paragraph>().Last()));
        Assert.True(FigureGroupBuilder.TryFindGroupedCaptionParagraph(outBody.Elements<Paragraph>().ElementAt(1), out var capPara));
        Assert.Contains("図 1-1", OpenXmlHelpers.GetParagraphPlainText(capPara!));
    }

    [Fact]
    public void UngroupableFigures_OleObject_OuterTextBox_AndUngroupedFallback_GetCaptionsAndNeverSplitAcrossPages()
    {
        var path = Path.Combine(_tempDir, "ungroupable_keepnext.docx");
        using (var doc = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.Document = new Document(new Body());
            SampleDocumentGenerator.AddDefaultStyles(main);
            var body = main.Document.Body!;

            body.AppendChild(SampleDocumentGenerator.CreateStyledParagraph("Heading1", "1. 非グループ図の分離防止"));

            // 1. EmbeddedObject (<w:object>) figure
            var oleObj = new EmbeddedObject(new Vml.Shape { Style = "width:240pt;height:140pt" });
            body.AppendChild(new Paragraph(new Run(oleObj)));

            // 2. Drawing inside an outer TextBoxContent (<w:txbxContent>)
            var innerDrawing = (Drawing)SampleDocumentGenerator.CreateDrawingParagraph(180 * 12700L, 100 * 12700L, "InnerTxbxFig")
                .Descendants<Drawing>().First().CloneNode(true);
            var outerShape = new WPS.WordprocessingShape(
                new WPS.NonVisualDrawingProperties { Id = 301U, Name = "OuterContainer" },
                new WPS.NonVisualDrawingShapeProperties { TextBox = true },
                new WPS.ShapeProperties(
                    new A.Transform2D(new A.Offset { X = 0L, Y = 0L }, new A.Extents { Cx = 3200000L, Cy = 2400000L }),
                    new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle }),
                new WPS.TextBoxInfo2(new TextBoxContent(new Paragraph(new Run(innerDrawing)))) { Id = 10 },
                new WPS.TextBodyProperties { Wrap = A.TextWrappingValues.Square });
            var outerInline = new DW.Inline(
                new DW.Extent { Cx = 3200000L, Cy = 2400000L },
                new DW.EffectExtent { LeftEdge = 0L, TopEdge = 0L, RightEdge = 0L, BottomEdge = 0L },
                new DW.DocProperties { Id = 302U, Name = "OuterDoc" },
                new DW.NonVisualGraphicFrameDrawingProperties(),
                new A.Graphic(new A.GraphicData(outerShape) { Uri = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape" }));
            body.AppendChild(new Paragraph(new Run(new Drawing(outerInline))));

            // 3. Inline figure with 1 blank line before manual caption (tested with grouping disabled)
            body.AppendChild(SampleDocumentGenerator.CreateDrawingParagraph(240 * 12700L, 140 * 12700L, "BlankGapFig"));
            body.AppendChild(new Paragraph());
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("図3 空行を挟んだ図"));

            main.Document.Save();
        }

        var profile = LinterProfile.CreateDefault();
        profile.Rules.Figures.GroupFigureWithCaption = false;
        var orch = new AnalysisOrchestrator();
        var res = orch.AnalyzeFile(path, profile);

        Assert.Equal(4, res.TotalFigures); // 1 OLE + 1 outer-textbox shape + 1 inner drawing + 1 BlankGapFig
        Assert.Equal(3, res.Diagnostics.Count(d => d.RuleId == "FIG-01"));
        Assert.Single(res.Diagnostics, d => d.RuleId == "FIG-02");

        var cleanOut = Path.Combine(_tempDir, "ungroupable_keepnext_clean.docx");
        var writeRes = orch.ApplyAndWrite(path, res, profile, new OutputOptions { Mode = OutputMode.Clean, OutputPath = cleanOut });
        Assert.True(writeRes.ValidationErrorCount == 0, string.Join("\n", writeRes.ValidationErrors));

        using var outDoc = WordprocessingDocument.Open(cleanOut, false);
        var outBody = outDoc.MainDocumentPart!.Document!.Body!;

        // No nested TextBoxContent inside TextBoxContent
        Assert.False(outBody.Descendants<TextBoxContent>().Any(tb => tb.Ancestors<TextBoxContent>().Any()));

        // OLE paragraph must have KeepNext + KeepLines
        var olePara = outBody.Elements<Paragraph>().First(p => p.Descendants<EmbeddedObject>().Any());
        Assert.NotNull(olePara.ParagraphProperties?.KeepNext);
        Assert.NotNull(olePara.ParagraphProperties?.KeepLines);

        // BlankGapFig must have KeepNext + KeepLines and its blank spacer removed before its caption
        var blankGapPara = outBody.Elements<Paragraph>().First(p =>
            p.Descendants<DW.DocProperties>().Any(d => d.Name?.Value == "BlankGapFig"));
        Assert.NotNull(blankGapPara.ParagraphProperties?.KeepNext);
        Assert.NotNull(blankGapPara.ParagraphProperties?.KeepLines);
        var nextAfterBlankGap = blankGapPara.NextSibling<Paragraph>()!;
        Assert.Contains("図 1-4", OpenXmlHelpers.GetParagraphPlainText(nextAfterBlankGap));
    }

    [Fact]
    public void LegacyVmlImagedataPicture_UpgradesToGroupedWgpWithCaption()
    {
        var path = Path.Combine(_tempDir, "vml_upgrade.docx");
        byte[] png1x1 = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=");
        using (var doc = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.Document = new Document(new Body());
            SampleDocumentGenerator.AddDefaultStyles(main);
            var imgPart = main.AddImagePart(ImagePartType.Png);
            using (var ms = new MemoryStream(png1x1)) imgPart.FeedData(ms);
            string relId = main.GetIdOfPart(imgPart);

            var body = main.Document.Body!;
            body.AppendChild(SampleDocumentGenerator.CreateStyledParagraph("Heading1", "1. VML画像グループ化"));
            var pict = new Picture(new Vml.Shape(new Vml.ImageData { RelationshipId = relId })
            {
                Style = "width:220pt;height:140pt"
            });
            body.AppendChild(new Paragraph(new Run(pict)));
            main.Document.Save();
        }

        var profile = LinterProfile.CreateDefault();
        var orch = new AnalysisOrchestrator();
        var res = orch.AnalyzeFile(path, profile);

        Assert.Single(res.Diagnostics, d => d.RuleId == "FIG-01");

        var cleanOut = Path.Combine(_tempDir, "vml_upgrade_clean.docx");
        var writeRes = orch.ApplyAndWrite(path, res, profile, new OutputOptions { Mode = OutputMode.Clean, OutputPath = cleanOut });
        Assert.True(writeRes.ValidationErrorCount == 0, string.Join("\n", writeRes.ValidationErrors));

        using var outDoc = WordprocessingDocument.Open(cleanOut, false);
        var wgp = outDoc.MainDocumentPart!.Document!.Body!.Descendants<WPG.WordprocessingGroup>().Single();
        Assert.Single(wgp.Elements<PIC.Picture>());
        Assert.True(FigureGroupBuilder.TryFindGroupedCaptionParagraph(
            outDoc.MainDocumentPart.Document.Body.Elements<Paragraph>().ElementAt(1), out var capPara));
        Assert.Contains("図 1-1", OpenXmlHelpers.GetParagraphPlainText(capPara!));
    }
}
