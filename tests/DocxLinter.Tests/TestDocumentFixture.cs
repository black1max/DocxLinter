using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using A = DocumentFormat.OpenXml.Drawing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using PIC = DocumentFormat.OpenXml.Drawing.Pictures;

namespace DocxLinter.Core.Services;

internal static class SampleDocumentGenerator
{
    private static int _nextDrawingId;

    public static void GenerateSampleDocument(string outputPath)
    {
        var dir = Path.GetDirectoryName(outputPath);
        if (!string.IsNullOrWhiteSpace(dir))
            Directory.CreateDirectory(dir);

        using var doc = WordprocessingDocument.Create(outputPath, WordprocessingDocumentType.Document);
        var mainPart = doc.AddMainDocumentPart();
        mainPart.Document = new Document(new Body());
        var body = mainPart.Document.Body!;

        AddDefaultStyles(mainPart);
        AddSampleNumbering(mainPart);

        // Chapter 1
        body.AppendChild(CreateStyledParagraph("Heading1", "1. システム概要"));
        body.AppendChild(CreatePlainParagraph("　本仕様書は、自動整形エンジンの動作検証用サンプル文書です。詳細は図1を参照してください。"));

        // Direct override (STY-01) + IND-04
        var overrideP = new Paragraph(
            new ParagraphProperties(
                new ParagraphStyleId { Val = "Normal" },
                new Indentation { Left = "360", Right = "240", FirstLine = "205" }),
            new Run(new Text("この段落は直接書式でインデントが上書きされています。")));
        body.AppendChild(overrideP);

        // Empty paragraphs (PAR-01)
        body.AppendChild(new Paragraph());
        body.AppendChild(new Paragraph());

        // Pseudo-heading (STY-02)
        var pseudoH = new Paragraph(
            new ParagraphProperties(new ParagraphStyleId { Val = "Normal" }),
            new Run(
                new RunProperties(new Bold(), new FontSize { Val = "28" }),
                new Text("1.1 背景と目的")));
        body.AppendChild(pseudoH);

        // Heading level skip (STR-01): Heading1 -> Heading3
        body.AppendChild(CreateStyledParagraph("Heading3", "1.1.1 導入背景（見出しレベル飛び）"));

        // Large Figure without caption (FIG-01 + FIG-04)
        body.AppendChild(CreateDrawingParagraph(3200000L, 2000000L, "SampleDiagram1"));
        body.AppendChild(CreatePlainParagraph("上記の図はシステム全体構成を示します。"));

        // Small inline icon (<50pt, must NOT get a caption)
        body.AppendChild(CreateDrawingParagraph(200000L, 200000L, "SmallIcon"));

        // Chapter 2 + manual figure caption (FIG-02) + cross-ref (FIG-03) + broken ref (FIG-05)
        body.AppendChild(CreateStyledParagraph("Heading1", "2. 処理フロー"));
        body.AppendChild(CreateDrawingParagraph(3000000L, 1800000L, "SampleDiagram2"));
        body.AppendChild(CreatePlainParagraph("図1 処理シーケンス図"));
        body.AppendChild(CreatePlainParagraph("処理の詳細は図1および図99を参照してください。"));

        // Soft break misuse (PAR-02)
        body.AppendChild(new Paragraph(
            new ParagraphProperties(new ParagraphStyleId { Val = "Normal" }),
            new Run(
                new Text("1行目のテキスト"),
                new Break(),
                new Text("2行目のテキスト（Shift+Enter）"))));

        // Bullet list with fragmented numIds (STR-03)
        body.AppendChild(CreateNumberedParagraph("Normal", 1, 0, "箇条書き項目 A"));
        body.AppendChild(CreateNumberedParagraph("Normal", 2, 0, "箇条書き項目 B（別numId）"));

        // Chapter 3: Japanese prose proofreading samples (PRS-01..PRS-06)
        body.AppendChild(CreateStyledParagraph("Heading1", "3. 文章校正検証サンプル"));
        body.AppendChild(CreatePlainParagraph("ここでは文章校正機能の動作を確認します。ただし一部は常体である。"));
        body.AppendChild(CreatePlainParagraph("サーバ上のファイルを確認する事が出来ます。詳細は㈱サンプルの①を参照して下さい。"));
        body.AppendChild(CreatePlainParagraph("この段落には「閉じ忘れの括弧が含まれています。"));
        body.AppendChild(CreatePlainParagraph("まず最初に、画面が見れることを確認することが可能である。システムの設定の項目の内容の検証結果を確認します。"));

        mainPart.Document.Save();
    }

    public static Paragraph CreateStyledParagraph(string styleId, string text) =>
        new(
            new ParagraphProperties(new ParagraphStyleId { Val = styleId }),
            new Run(new Text(text) { Space = SpaceProcessingModeValues.Preserve }));

    public static Paragraph CreatePlainParagraph(string text) =>
        new(
            new ParagraphProperties(new ParagraphStyleId { Val = "Normal" }),
            new Run(new Text(text) { Space = SpaceProcessingModeValues.Preserve }));

    public static Paragraph CreateNumberedParagraph(string styleId, int numId, int ilvl, string text) =>
        new(
            new ParagraphProperties(
                new ParagraphStyleId { Val = styleId },
                new NumberingProperties(
                    new NumberingLevelReference { Val = ilvl },
                    new NumberingId { Val = numId })),
            new Run(new Text(text) { Space = SpaceProcessingModeValues.Preserve }));

    public static Paragraph CreateDrawingParagraph(long cxEmu, long cyEmu, string name)
    {
        uint drawingId = (uint)Interlocked.Increment(ref _nextDrawingId);
        var drawing = new Drawing(
            new DW.Inline(
                new DW.Extent { Cx = cxEmu, Cy = cyEmu },
                new DW.EffectExtent { LeftEdge = 0L, TopEdge = 0L, RightEdge = 0L, BottomEdge = 0L },
                new DW.DocProperties { Id = drawingId, Name = name },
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
                DistanceFromRight = 0U
            });

        return new Paragraph(
            new ParagraphProperties(new ParagraphStyleId { Val = "Normal" }),
            new Run(drawing));
    }

    public static void AddDefaultStyles(MainDocumentPart mainPart)
    {
        var stylesPart = mainPart.StyleDefinitionsPart ?? mainPart.AddNewPart<StyleDefinitionsPart>();
        stylesPart.Styles = new Styles(
            new DocDefaults(
                new RunPropertiesDefault(new RunPropertiesBaseStyle(new FontSize { Val = "21" }, new FontSizeComplexScript { Val = "21" })),
                new ParagraphPropertiesDefault()),
            new Style
            {
                Type = StyleValues.Paragraph,
                StyleId = "Normal",
                Default = true,
                StyleName = new StyleName { Val = "Normal" }
            },
            new Style
            {
                Type = StyleValues.Paragraph,
                StyleId = "Heading1",
                StyleName = new StyleName { Val = "heading 1" },
                BasedOn = new BasedOn { Val = "Normal" },
                StyleParagraphProperties = new StyleParagraphProperties { OutlineLevel = new OutlineLevel { Val = 0 } },
                StyleRunProperties = new StyleRunProperties { Bold = new Bold(), FontSize = new FontSize { Val = "32" } }
            },
            new Style
            {
                Type = StyleValues.Paragraph,
                StyleId = "Heading2",
                StyleName = new StyleName { Val = "heading 2" },
                BasedOn = new BasedOn { Val = "Normal" },
                StyleParagraphProperties = new StyleParagraphProperties { OutlineLevel = new OutlineLevel { Val = 1 } },
                StyleRunProperties = new StyleRunProperties { Bold = new Bold(), FontSize = new FontSize { Val = "26" } }
            },
            new Style
            {
                Type = StyleValues.Paragraph,
                StyleId = "Heading3",
                StyleName = new StyleName { Val = "heading 3" },
                BasedOn = new BasedOn { Val = "Normal" },
                StyleParagraphProperties = new StyleParagraphProperties { OutlineLevel = new OutlineLevel { Val = 2 } },
                StyleRunProperties = new StyleRunProperties { Bold = new Bold(), FontSize = new FontSize { Val = "22" } }
            },
            new Style
            {
                Type = StyleValues.Paragraph,
                StyleId = "Caption",
                StyleName = new StyleName { Val = "caption" },
                BasedOn = new BasedOn { Val = "Normal" },
                StyleRunProperties = new StyleRunProperties { FontSize = new FontSize { Val = "19" } }
            });
    }

    public static void AddSampleNumbering(MainDocumentPart mainPart)
    {
        var part = mainPart.NumberingDefinitionsPart ?? mainPart.AddNewPart<NumberingDefinitionsPart>();
        part.Numbering = new Numbering(
            new AbstractNum(
                new Level(
                    new StartNumberingValue { Val = 1 },
                    new NumberingFormat { Val = NumberFormatValues.Bullet },
                    new LevelText { Val = "・" },
                    new PreviousParagraphProperties(new Indentation { Left = "420", Hanging = "210" }))
                { LevelIndex = 0 })
            { AbstractNumberId = 1 },
            new AbstractNum(
                new Level(
                    new StartNumberingValue { Val = 1 },
                    new NumberingFormat { Val = NumberFormatValues.Bullet },
                    new LevelText { Val = "●" },
                    new PreviousParagraphProperties(new Indentation { Left = "720", Hanging = "360" }))
                { LevelIndex = 0 })
            { AbstractNumberId = 2 },
            new NumberingInstance(new AbstractNumId { Val = 1 }) { NumberID = 1 },
            new NumberingInstance(new AbstractNumId { Val = 2 }) { NumberID = 2 });
    }
}
