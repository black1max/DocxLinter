using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxLinter.Core.Models;
using A = DocumentFormat.OpenXml.Drawing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using PIC = DocumentFormat.OpenXml.Drawing.Pictures;
using WPG = DocumentFormat.OpenXml.Office2010.Word.DrawingGroup;
using WPS = DocumentFormat.OpenXml.Office2010.Word.DrawingShape;

namespace DocxLinter.Core.Engine;

public static class FigureGroupBuilder
{
    private const string WpgNamespace = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup";
    private const string WpsNamespace = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
    private const string McNamespace = "http://schemas.openxmlformats.org/markup-compatibility/2006";

    public static bool TryFindGroupedCaptionParagraph(Paragraph figPara, out Paragraph? groupedCaptionPara)
    {
        groupedCaptionPara = null;
        foreach (var d in figPara.Descendants<Drawing>())
        {
            if (d.Ancestors<AlternateContentFallback>().Any()) continue;
            if (d.Ancestors<Paragraph>().FirstOrDefault() != figPara) continue;

            var wgp = d.Descendants<WPG.WordprocessingGroup>().FirstOrDefault();
            if (wgp is null) continue;

            bool hasVisualFigure = wgp.Descendants<PIC.Picture>().Any() ||
                                   wgp.Elements<WPG.GroupShape>().Any() ||
                                   wgp.Elements<WPS.WordprocessingShape>().Any(s => s.GetFirstChild<WPS.TextBoxInfo2>() is null);
            if (!hasVisualFigure) continue;

            var capPara = wgp.Elements<WPS.WordprocessingShape>()
                .Select(s => s.GetFirstChild<WPS.TextBoxInfo2>()?.GetFirstChild<TextBoxContent>()?.GetFirstChild<Paragraph>())
                .FirstOrDefault(p => p is not null);

            if (capPara is not null)
            {
                groupedCaptionPara = capPara;
                return true;
            }
        }
        return false;
    }

    public static bool CanGroupFigureDrawing(Paragraph figPara)
    {
        if (TryFindGroupedCaptionParagraph(figPara, out _))
            return false;

        return FindTargetDrawingContainer(figPara) is not null;
    }

    public static void EnsureWordDrawingGroupNamespaces(Document? document)
    {
        if (document is null) return;

        void EnsureNs(string prefix, string uri)
        {
            if (document.LookupNamespace(prefix) is null)
                document.AddNamespaceDeclaration(prefix, uri);
        }

        EnsureNs("mc", McNamespace);
        EnsureNs("wpg", WpgNamespace);
        EnsureNs("wps", WpsNamespace);

        var ignorable = document.MCAttributes?.Ignorable?.Value ?? "";
        var tokens = ignorable.Split(' ', StringSplitOptions.RemoveEmptyEntries).ToHashSet(StringComparer.Ordinal);
        bool changed = false;
        if (tokens.Add("wpg")) changed = true;
        if (tokens.Add("wps")) changed = true;

        if (changed)
        {
            document.MCAttributes ??= new MarkupCompatibilityAttributes();
            document.MCAttributes.Ignorable = string.Join(" ", tokens);
        }
    }

    public static void FindMaxDrawingAndTextBoxIds(Body body, out uint nextDrawingId, out ushort nextTextBoxId)
    {
        uint maxDrawId = 1;
        ushort maxTxbxId = 1;

        foreach (var el in body.Descendants())
        {
            switch (el)
            {
                case DW.DocProperties dp when dp.Id?.Value is uint id1:
                    if (id1 > maxDrawId) maxDrawId = id1;
                    break;
                case PIC.NonVisualDrawingProperties picPr when picPr.Id?.Value is uint id2:
                    if (id2 > maxDrawId) maxDrawId = id2;
                    break;
                case WPG.NonVisualDrawingProperties wpgPr when wpgPr.Id?.Value is uint id3:
                    if (id3 > maxDrawId) maxDrawId = id3;
                    break;
                case WPS.NonVisualDrawingProperties wpsPr when wpsPr.Id?.Value is uint id4:
                    if (id4 > maxDrawId) maxDrawId = id4;
                    break;
                case WPS.TextBoxInfo2 tb when tb.Id?.Value is ushort tbId:
                    if (tbId > maxTxbxId) maxTxbxId = tbId;
                    break;
            }
        }

        nextDrawingId = maxDrawId + 1;
        nextTextBoxId = (ushort)Math.Min(ushort.MaxValue - 1, maxTxbxId + 1);
    }

    public static bool GroupFigureWithCaptionParagraph(
        Paragraph figPara,
        Paragraph captionPara,
        FiguresRuleConfig cfg,
        ref uint nextDrawingId,
        ref ushort nextTextBoxId)
    {
        var target = FindTargetDrawingContainer(figPara);
        if (target is null) return false;

        var (drawing, inline, anchor, graphic, graphicData, picCx, picCy) = target.Value;

        // If drawing is inside AlternateContent, replace AlternateContent with unwrapped Drawing
        if (drawing.Parent is AlternateContentChoice choice && choice.Parent is AlternateContent ac)
        {
            var unwrapped = (Drawing)drawing.CloneNode(true);
            ac.InsertBeforeSelf(unwrapped);
            ac.Remove();

            inline = unwrapped.GetFirstChild<DW.Inline>();
            anchor = unwrapped.GetFirstChild<DW.Anchor>();
            graphic = inline?.GetFirstChild<A.Graphic>() ?? anchor?.GetFirstChild<A.Graphic>();
            graphicData = graphic?.GetFirstChild<A.GraphicData>();
            if (graphic is null || graphicData is null) return false;
        }

        // Compute group & caption geometry
        const long emuPerPt = 12700L;
        long minCapWidthEmu = 220L * emuPerPt;
        long maxCapWidthEmu = 420L * emuPerPt;
        long groupCx = Math.Max(picCx, Math.Min(maxCapWidthEmu, minCapWidthEmu));
        long picOffsetX = (groupCx - picCx) / 2;
        long gapEmu = 4L * emuPerPt;

        string capPlain = OpenXmlHelpers.GetParagraphPlainText(captionPara).Trim();
        int charsPerLine = Math.Max(12, (int)(OpenXmlHelpers.EmuToPoints(groupCx) / 10.5));
        int lines = Math.Max(1, (int)Math.Ceiling(Math.Max(1, capPlain.Length) / (double)charsPerLine));
        long capCy = (lines * 18L + 6L) * emuPerPt;
        long groupCy = picCy + gapEmu + capCy;

        bool captionAbove = cfg.CaptionPosition.Equals("Above", StringComparison.OrdinalIgnoreCase);
        long picOffsetY = captionAbove ? (capCy + gapEmu) : 0L;
        long capOffsetY = captionAbove ? 0L : (picCy + gapEmu);

        // Normalize caption paragraph for inside textbox
        var cleanCapPara = (Paragraph)captionPara.CloneNode(true);
        cleanCapPara.ParagraphProperties ??= new ParagraphProperties();
        cleanCapPara.ParagraphProperties.ParagraphPropertiesChange = null;
        cleanCapPara.ParagraphProperties.ParagraphStyleId = new ParagraphStyleId { Val = cfg.CaptionStyleId };
        cleanCapPara.ParagraphProperties.Justification = new Justification { Val = OpenXmlHelpers.ParseJustification(cfg.Alignment) };
        cleanCapPara.ParagraphProperties.Indentation = new Indentation { Left = "0", LeftChars = 0, FirstLine = "0", FirstLineChars = 0 };
        cleanCapPara.ParagraphProperties.KeepNext = null;
        if (cleanCapPara.ParagraphProperties.ParagraphMarkRunProperties is { } pmr)
        {
            pmr.Deleted = null;
            pmr.Inserted = null;
        }

        // Build WordprocessingGroup (<wpg:wgp>)
        var wgp = new WPG.WordprocessingGroup
        {
            NonVisualGroupDrawingShapeProperties = new WPG.NonVisualGroupDrawingShapeProperties(),
            GroupShapeProperties = new WPG.GroupShapeProperties
            {
                TransformGroup = new A.TransformGroup
                {
                    Offset = new A.Offset { X = 0L, Y = 0L },
                    Extents = new A.Extents { Cx = groupCx, Cy = groupCy },
                    ChildOffset = new A.ChildOffset { X = 0L, Y = 0L },
                    ChildExtents = new A.ChildExtents { Cx = groupCx, Cy = groupCy }
                }
            }
        };

        // Child 1: Visual figure (Picture, WordprocessingShape, or nested WordprocessingGroup)
        if (graphicData.GetFirstChild<PIC.Picture>() is { } pic)
        {
            var clonedPic = (PIC.Picture)pic.CloneNode(true);
            var picNvPr = clonedPic.NonVisualPictureProperties?.NonVisualDrawingProperties;
            if (picNvPr is not null)
                picNvPr.Id = nextDrawingId++;
            if (clonedPic.ShapeProperties?.Transform2D is { } picXfrm)
            {
                picXfrm.Offset = new A.Offset { X = 0L, Y = 0L };
                picXfrm.Extents = new A.Extents { Cx = picCx, Cy = picCy };
            }

            uint frameId = nextDrawingId++;
            var gf = new WPG.GraphicFrame
            {
                NonVisualDrawingProperties = new WPG.NonVisualDrawingProperties { Id = frameId, Name = $"PictureFrame {frameId}" },
                NonVisualGraphicFrameProperties = new WPG.NonVisualGraphicFrameProperties(),
                Transform2D = new WPG.Transform2D
                {
                    Offset = new A.Offset { X = picOffsetX, Y = picOffsetY },
                    Extents = new A.Extents { Cx = picCx, Cy = picCy }
                },
                Graphic = new A.Graphic(new A.GraphicData(clonedPic)
                {
                    Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture"
                })
            };
            wgp.AppendChild(gf);
        }
        else if (graphicData.GetFirstChild<WPS.WordprocessingShape>() is { } existingShape)
        {
            var clonedShape = (WPS.WordprocessingShape)existingShape.CloneNode(true);
            uint shapeId = nextDrawingId++;
            clonedShape.NonVisualDrawingProperties = new WPS.NonVisualDrawingProperties { Id = shapeId, Name = $"Shape {shapeId}" };
            var spPr = clonedShape.GetFirstChild<WPS.ShapeProperties>();
            if (spPr is not null)
            {
                var xfrm = spPr.GetFirstChild<A.Transform2D>();
                if (xfrm is null)
                {
                    xfrm = new A.Transform2D();
                    spPr.PrependChild(xfrm);
                }
                xfrm.Offset = new A.Offset { X = picOffsetX, Y = picOffsetY };
                xfrm.Extents = new A.Extents { Cx = picCx, Cy = picCy };
            }
            wgp.AppendChild(clonedShape);
        }
        else if (graphicData.GetFirstChild<WPG.WordprocessingGroup>() is { } innerWgp)
        {
            uint grpId = nextDrawingId++;
            var grpShape = new WPG.GroupShape
            {
                NonVisualDrawingProperties = new WPG.NonVisualDrawingProperties { Id = grpId, Name = $"DiagramGroup {grpId}" },
                NonVisualGroupDrawingShapeProperties = innerWgp.NonVisualGroupDrawingShapeProperties is not null
                    ? (WPG.NonVisualGroupDrawingShapeProperties)innerWgp.NonVisualGroupDrawingShapeProperties.CloneNode(true)
                    : new WPG.NonVisualGroupDrawingShapeProperties(),
                GroupShapeProperties = new WPG.GroupShapeProperties
                {
                    TransformGroup = new A.TransformGroup
                    {
                        Offset = new A.Offset { X = picOffsetX, Y = picOffsetY },
                        Extents = new A.Extents { Cx = picCx, Cy = picCy },
                        ChildOffset = innerWgp.GroupShapeProperties?.TransformGroup?.ChildOffset is { } co
                            ? (A.ChildOffset)co.CloneNode(true)
                            : new A.ChildOffset { X = 0L, Y = 0L },
                        ChildExtents = innerWgp.GroupShapeProperties?.TransformGroup?.ChildExtents is { } ce
                            ? (A.ChildExtents)ce.CloneNode(true)
                            : new A.ChildExtents { Cx = picCx, Cy = picCy }
                    }
                }
            };

            foreach (var child in innerWgp.ChildElements)
            {
                if (child is WPG.NonVisualDrawingProperties or WPG.NonVisualGroupDrawingShapeProperties or WPG.GroupShapeProperties)
                    continue;
                var clonedChild = child.CloneNode(true);
                RefreshChildIds(clonedChild, ref nextDrawingId, ref nextTextBoxId);
                grpShape.AppendChild(clonedChild);
            }
            wgp.AppendChild(grpShape);
        }
        else
        {
            return false;
        }

        // Child 2: Caption TextBox (<wps:wsp>)
        uint capShapeId = nextDrawingId++;
        var capShape = new WPS.WordprocessingShape
        {
            NonVisualDrawingProperties = new WPS.NonVisualDrawingProperties { Id = capShapeId, Name = $"CaptionTextBox {capShapeId}" }
        };
        capShape.AppendChild(new WPS.NonVisualDrawingShapeProperties { TextBox = true });

        var capSpPr = new WPS.ShapeProperties();
        capSpPr.AppendChild(new A.Transform2D(
            new A.Offset { X = 0L, Y = capOffsetY },
            new A.Extents { Cx = groupCx, Cy = capCy }));
        capSpPr.AppendChild(new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle });
        capSpPr.AppendChild(new A.NoFill());
        capSpPr.AppendChild(new A.Outline(new A.NoFill()));
        capShape.AppendChild(capSpPr);

        capShape.AppendChild(new WPS.TextBoxInfo2
        {
            Id = nextTextBoxId++,
            TextBoxContent = new TextBoxContent(cleanCapPara)
        });

        var bodyPr = new WPS.TextBodyProperties
        {
            LeftInset = 0,
            TopInset = 25400,
            RightInset = 0,
            BottomInset = 0,
            Wrap = A.TextWrappingValues.Square
        };
        bodyPr.AppendChild(new A.ShapeAutoFit());
        capShape.AppendChild(bodyPr);
        wgp.AppendChild(capShape);

        // Update outer Inline/Anchor extent & replace GraphicData
        uint outerId = nextDrawingId++;
        if (inline is not null)
        {
            inline.Extent ??= new DW.Extent();
            inline.Extent.Cx = groupCx;
            inline.Extent.Cy = groupCy;
            if (inline.DocProperties is not null)
            {
                inline.DocProperties.Id = outerId;
                inline.DocProperties.Name = $"FigureGroup {outerId}";
            }
        }
        else if (anchor is not null)
        {
            anchor.Extent ??= new DW.Extent();
            anchor.Extent.Cx = groupCx;
            anchor.Extent.Cy = groupCy;
            if (anchor.GetFirstChild<DW.DocProperties>() is { } dp)
            {
                dp.Id = outerId;
                dp.Name = $"FigureGroup {outerId}";
            }
        }

        var newGd = new A.GraphicData(wgp) { Uri = WpgNamespace };
        graphicData.InsertBeforeSelf(newGd);
        graphicData.Remove();

        return true;
    }

    private static void RefreshChildIds(OpenXmlElement root, ref uint nextDrawingId, ref ushort nextTextBoxId)
    {
        foreach (var el in root.Descendants().Prepend(root))
        {
            switch (el)
            {
                case PIC.NonVisualDrawingProperties p when p.Id is not null:
                    p.Id = nextDrawingId++;
                    break;
                case WPG.NonVisualDrawingProperties g when g.Id is not null:
                    g.Id = nextDrawingId++;
                    break;
                case WPS.NonVisualDrawingProperties s when s.Id is not null:
                    s.Id = nextDrawingId++;
                    break;
                case WPS.TextBoxInfo2 tb when tb.Id is not null:
                    tb.Id = nextTextBoxId++;
                    break;
            }
        }
    }

    private static (Drawing Drawing, DW.Inline? Inline, DW.Anchor? Anchor, A.Graphic Graphic, A.GraphicData GraphicData, long Cx, long Cy)?
        FindTargetDrawingContainer(Paragraph figPara)
    {
        foreach (var d in figPara.Descendants<Drawing>())
        {
            if (d.Ancestors<AlternateContentFallback>().Any()) continue;
            if (d.Ancestors<Paragraph>().FirstOrDefault() != figPara) continue;

            if (d.GetFirstChild<DW.Inline>() is { } inline &&
                inline.Extent?.Cx?.Value is long icx and > 0 &&
                inline.Extent?.Cy?.Value is long icy and > 0 &&
                inline.GetFirstChild<A.Graphic>() is { } ig &&
                ig.GetFirstChild<A.GraphicData>() is { } igd &&
                IsSupportedGroupableGraphicData(igd))
            {
                return (d, inline, null, ig, igd, icx, icy);
            }

            if (d.GetFirstChild<DW.Anchor>() is { } anchor &&
                anchor.Extent?.Cx?.Value is long acx and > 0 &&
                anchor.Extent?.Cy?.Value is long acy and > 0 &&
                anchor.GetFirstChild<A.Graphic>() is { } ag &&
                ag.GetFirstChild<A.GraphicData>() is { } agd &&
                IsSupportedGroupableGraphicData(agd))
            {
                return (d, null, anchor, ag, agd, acx, acy);
            }
        }
        return null;
    }

    private static bool IsSupportedGroupableGraphicData(A.GraphicData gd) =>
        gd.GetFirstChild<PIC.Picture>() is not null ||
        gd.GetFirstChild<WPS.WordprocessingShape>() is not null ||
        gd.GetFirstChild<WPG.WordprocessingGroup>() is not null;
}
