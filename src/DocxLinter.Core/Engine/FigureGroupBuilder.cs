using System.Globalization;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxLinter.Core.Models;
using A = DocumentFormat.OpenXml.Drawing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using PIC = DocumentFormat.OpenXml.Drawing.Pictures;
using Vml = DocumentFormat.OpenXml.Vml;
using VmlWord = DocumentFormat.OpenXml.Vml.Wordprocessing;
using WPG = DocumentFormat.OpenXml.Office2010.Word.DrawingGroup;
using WPS = DocumentFormat.OpenXml.Office2010.Word.DrawingShape;

namespace DocxLinter.Core.Engine;

public static class FigureGroupBuilder
{
    private const string WpgNamespace = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup";
    private const string WpsNamespace = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
    private const string McNamespace = "http://schemas.openxmlformats.org/markup-compatibility/2006";

    public static bool TryFindGroupedCaptionParagraph(Paragraph figPara, out Paragraph? groupedCaptionPara, string? captionStyleId = null)
    {
        groupedCaptionPara = null;
        foreach (var d in figPara.Descendants<Drawing>())
        {
            if (d.Ancestors<AlternateContentFallback>().Any()) continue;
            if (d.Ancestors<Paragraph>().FirstOrDefault() != figPara) continue;

            if (TryFindGroupedCaptionOnElement(d, captionStyleId, out groupedCaptionPara))
                return true;
        }
        return false;
    }

    public static bool TryFindGroupedCaptionOnElement(OpenXmlElement figureEl, string? captionStyleId, out Paragraph? groupedCaptionPara)
    {
        groupedCaptionPara = null;
        if (figureEl is not Drawing d)
            return false;

        var wgp = d.Descendants<WPG.WordprocessingGroup>().FirstOrDefault();
        if (wgp is null) return false;

        bool hasVisualFigure = wgp.Descendants<PIC.Picture>().Any() ||
                               wgp.Elements<WPG.GroupShape>().Any() ||
                               wgp.Elements<WPG.GraphicFrame>().Any() ||
                               wgp.Elements<WPS.WordprocessingShape>().Any(s => s.GetFirstChild<WPS.TextBoxInfo2>() is null);
        if (!hasVisualFigure) return false;

        foreach (var s in wgp.Elements<WPS.WordprocessingShape>())
        {
            var capPara = s.GetFirstChild<WPS.TextBoxInfo2>()?.GetFirstChild<TextBoxContent>()?.GetFirstChild<Paragraph>();
            if (capPara is null) continue;

            bool isNamedCaptionBox = s.NonVisualDrawingProperties?.Name?.Value?
                .StartsWith("CaptionTextBox", StringComparison.OrdinalIgnoreCase) == true;
            if (isNamedCaptionBox)
            {
                groupedCaptionPara = capPara;
                return true;
            }

            if (FieldBuilder.ParseFields(capPara).Any(f => f.FieldType == ParsedFieldType.Seq))
            {
                groupedCaptionPara = capPara;
                return true;
            }

            var sid = capPara.ParagraphProperties?.ParagraphStyleId?.Val?.Value;
            if (!string.IsNullOrEmpty(sid) &&
                (sid.Equals("Caption", StringComparison.OrdinalIgnoreCase) ||
                 sid.Equals("図表番号", StringComparison.OrdinalIgnoreCase) ||
                 (!string.IsNullOrEmpty(captionStyleId) && sid.Equals(captionStyleId, StringComparison.OrdinalIgnoreCase))))
            {
                groupedCaptionPara = capPara;
                return true;
            }

            var plain = OpenXmlHelpers.GetParagraphPlainText(capPara).Trim();
            if (CaptionAndCrossRefResolver.IsLikelyManualFigureCaptionText(plain, out _))
            {
                groupedCaptionPara = capPara;
                return true;
            }
        }
        return false;
    }

    public static bool CanGroupFigureDrawing(Paragraph figPara)
    {
        if (figPara.Ancestors<TextBoxContent>().Any())
            return false;

        if (TryFindGroupedCaptionParagraph(figPara, out _))
            return false;

        if (FindTargetDrawingContainer(figPara) is not null)
            return true;

        return figPara.Descendants<Picture>()
            .Any(p => !p.Ancestors<AlternateContentFallback>().Any() &&
                      !p.Ancestors<EmbeddedObject>().Any() &&
                      p.Ancestors<Paragraph>().FirstOrDefault() == figPara &&
                      CanUpgradeSimpleVmlPicture(figPara, p));
    }

    public static bool CanGroupFigureElement(Paragraph figPara, OpenXmlElement figureEl)
    {
        if (figPara.Ancestors<TextBoxContent>().Any())
            return false;

        if (TryFindGroupedCaptionOnElement(figureEl, null, out _))
            return false;

        if (figureEl is Drawing d)
            return ExtractDrawingContainer(d, 0, 0) is not null;

        if (figureEl is Picture pict)
            return CanUpgradeSimpleVmlPicture(figPara, pict);

        return false;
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
        ref ushort nextTextBoxId,
        SectionPageMetrics? pageMetrics = null)
    {
        if (figPara.Ancestors<TextBoxContent>().Any())
            return false;

        var metrics = pageMetrics ?? SectionPageMetrics.DefaultA4();
        var target = FindTargetDrawingContainer(figPara, cfg.MinImageWidthPt, cfg.MinImageHeightPt);
        if (target is null)
        {
            var pict = figPara.Descendants<Picture>()
                .FirstOrDefault(p => !p.Ancestors<AlternateContentFallback>().Any() &&
                                     !p.Ancestors<EmbeddedObject>().Any() &&
                                     p.Ancestors<Paragraph>().FirstOrDefault() == figPara);
            if (pict is not null &&
                TryUpgradeSimpleVmlPictureToInlineDrawing(figPara, pict, metrics, ref nextDrawingId, out var upgraded) &&
                upgraded is not null)
            {
                target = ExtractDrawingContainer(upgraded, 0, 0);
            }
        }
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

        // Compute group & caption geometry (clamp picture size proportionally if it exceeds page body height/width)
        const long emuPerPt = 12700L;
        long minCapWidthEmu = 220L * emuPerPt;
        long maxCapWidthEmu = Math.Min(420L * emuPerPt, metrics.MaxBodyWidthEmu);
        long preliminaryGroupCx = Math.Max(Math.Min(picCx, metrics.MaxBodyWidthEmu), Math.Min(maxCapWidthEmu, minCapWidthEmu));
        long gapEmu = 4L * emuPerPt;

        string capPlain = OpenXmlHelpers.GetParagraphPlainText(captionPara).Trim();
        double emWidth = capPlain.Sum(ch => ch < 0x80 ? 0.58 : 1.05);
        double availEm = Math.Max(10.0, (OpenXmlHelpers.EmuToPoints(preliminaryGroupCx) - 8.0) / 10.5);
        int lines = Math.Max(1, (int)Math.Ceiling(Math.Max(1.0, emWidth) / availEm));
        long capCy = Math.Max(30L, lines * 20L + 10L) * emuPerPt;

        ClampDimensionsToPageBody(ref picCx, ref picCy, gapEmu + capCy, metrics);

        long groupCx = Math.Max(picCx, Math.Min(maxCapWidthEmu, minCapWidthEmu));
        long picOffsetX = (groupCx - picCx) / 2;
        long groupCy = picCy + gapEmu + capCy;

        bool captionAbove = cfg.CaptionPosition.Equals("Above", StringComparison.OrdinalIgnoreCase);
        long picOffsetY = captionAbove ? (capCy + gapEmu) : 0L;
        long capOffsetY = captionAbove ? 0L : (picCy + gapEmu);

        // Normalize caption paragraph for inside fixed-height textbox (explicitly reset spacing so text is never clipped)
        var cleanCapPara = (Paragraph)captionPara.CloneNode(true);
        cleanCapPara.ParagraphProperties ??= new ParagraphProperties();
        cleanCapPara.ParagraphProperties.ParagraphPropertiesChange = null;
        cleanCapPara.ParagraphProperties.ParagraphStyleId = new ParagraphStyleId { Val = cfg.CaptionStyleId };
        cleanCapPara.ParagraphProperties.KeepNext = null;
        cleanCapPara.ParagraphProperties.KeepLines = null;
        cleanCapPara.ParagraphProperties.PageBreakBefore = null;
        cleanCapPara.ParagraphProperties.SpacingBetweenLines = new SpacingBetweenLines
        {
            Before = "0",
            After = "0",
            Line = "240",
            LineRule = LineSpacingRuleValues.Auto
        };
        cleanCapPara.ParagraphProperties.Indentation = new Indentation
        {
            Left = "0",
            LeftChars = 0,
            Right = "0",
            RightChars = 0,
            FirstLine = "0",
            FirstLineChars = 0
        };
        cleanCapPara.ParagraphProperties.Justification = new Justification { Val = OpenXmlHelpers.ParseJustification(cfg.Alignment) };
        if (cleanCapPara.ParagraphProperties.ParagraphMarkRunProperties is { } pmr)
        {
            pmr.Deleted = null;
            pmr.Inserted = null;
        }

        // Build WordprocessingGroup (<wpg:wgp>) with <wpg:cNvPr> matching Word Desktop native serialization
        uint wgpId = nextDrawingId++;
        var wgp = new WPG.WordprocessingGroup
        {
            NonVisualDrawingProperties = new WPG.NonVisualDrawingProperties { Id = wgpId, Name = $"FigureGroup {wgpId}" },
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

        // Child 1: Visual figure (Picture directly in wpg:wgp, WordprocessingShape, or nested WordprocessingGroup)
        if (graphicData.GetFirstChild<PIC.Picture>() is { } pic)
        {
            var clonedPic = (PIC.Picture)pic.CloneNode(true);
            var picNvPr = clonedPic.NonVisualPictureProperties?.NonVisualDrawingProperties;
            if (picNvPr is not null)
                picNvPr.Id = nextDrawingId++;

            clonedPic.ShapeProperties ??= new PIC.ShapeProperties();
            var picXfrm = clonedPic.ShapeProperties.Transform2D;
            if (picXfrm is null)
            {
                picXfrm = new A.Transform2D();
                clonedPic.ShapeProperties.PrependChild(picXfrm);
            }
            picXfrm.Offset = new A.Offset { X = picOffsetX, Y = picOffsetY };
            picXfrm.Extents = new A.Extents { Cx = picCx, Cy = picCy };
            if (clonedPic.ShapeProperties.GetFirstChild<A.PresetGeometry>() is null)
                clonedPic.ShapeProperties.AppendChild(new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle });

            wgp.AppendChild(clonedPic);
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
            TopInset = 12700,
            RightInset = 0,
            BottomInset = 12700,
            Wrap = A.TextWrappingValues.Square,
            VerticalOverflow = A.TextVerticalOverflowValues.Overflow,
            Anchor = A.TextAnchoringTypeValues.Top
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

            if (string.IsNullOrWhiteSpace(OpenXmlHelpers.GetParagraphPlainText(figPara)))
            {
                var pPr = figPara.ParagraphProperties ?? figPara.PrependChild(new ParagraphProperties());
                pPr.KeepLines = new KeepLines();
                pPr.Indentation = new Indentation { Left = "0", LeftChars = 0, FirstLine = "0", FirstLineChars = 0 };
                pPr.SpacingBetweenLines ??= new SpacingBetweenLines();
                if (pPr.SpacingBetweenLines.LineRule?.Value == LineSpacingRuleValues.Exact)
                {
                    pPr.SpacingBetweenLines.Line = "240";
                    pPr.SpacingBetweenLines.LineRule = LineSpacingRuleValues.Auto;
                }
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
            ClampAnchorVerticalPositionToBody(anchor, groupCy, metrics);
        }

        var newGd = new A.GraphicData(wgp) { Uri = WpgNamespace };
        graphicData.InsertBeforeSelf(newGd);
        graphicData.Remove();

        return true;
    }

    public static bool NormalizeFigureOverlapAndFooterSafety(
        Paragraph p,
        SectionPageMetrics metrics,
        FiguresRuleConfig cfg,
        ref uint nextDrawingId,
        out Paragraph effectiveFigurePara)
    {
        effectiveFigurePara = p;
        bool changed = false;

        var prot = OpenXmlHelpers.AnalyzeProtection(p);
        if (!prot.HasDrawing || prot.IsFullPageBackgroundDrawing)
            return false;

        long captionReserveEmu = cfg.GroupFigureWithCaption && cfg.AutoFixGroupFigureWithCaption
            ? OpenXmlHelpers.PointsToEmu(30.0)
            : 0L;
        bool hasBodyText = !string.IsNullOrWhiteSpace(OpenXmlHelpers.GetParagraphPlainText(p));
        bool convertSingleAnchorToInline = prot.FloatingAnchorCount == 1 &&
                                           (prot.HasFrontNoWrapDrawing ||
                                            prot.HasBehindDocDrawing ||
                                            prot.HasTopBottomWrapDrawing ||
                                            (prot.HasSideWrapFloatingDrawing && prot.MaxImageWidthPt >= metrics.MaxBodyWidthPt * 0.72));

        // 1. Handle DrawingML <w:drawing> elements
        foreach (var d in p.Descendants<Drawing>().ToList())
        {
            if (d.Ancestors<AlternateContentFallback>().Any()) continue;
            if (d.Ancestors<Paragraph>().FirstOrDefault() != p) continue;

            if (d.GetFirstChild<DW.Inline>() is { } inline)
            {
                if (ClampInlineOrAnchorExtent(inline.Extent, inline.GetFirstChild<A.Graphic>(), captionReserveEmu, metrics))
                    changed = true;

                if (hasBodyText && inline.Extent?.Cy?.Value is long cy && cy > OpenXmlHelpers.PointsToEmu(30))
                {
                    // Ensure exact line spacing on inline-drawing paragraphs doesn't clip/overlap text
                    var pPr = p.ParagraphProperties ?? p.PrependChild(new ParagraphProperties());
                    if (pPr.SpacingBetweenLines?.LineRule?.Value == LineSpacingRuleValues.Exact)
                    {
                        pPr.SpacingBetweenLines.Line = "240";
                        pPr.SpacingBetweenLines.LineRule = LineSpacingRuleValues.Auto;
                        changed = true;
                    }
                }
                continue;
            }

            if (d.GetFirstChild<DW.Anchor>() is not { } anchor) continue;

            if (convertSingleAnchorToInline)
            {
                long originalOffsetEmu = 0;
                if (anchor.VerticalPosition?.PositionOffset?.Text is { } offTxt &&
                    long.TryParse(offTxt.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out var parsedOff))
                {
                    originalOffsetEmu = parsedOff;
                }

                var graphic = anchor.GetFirstChild<A.Graphic>();
                if (graphic is null) continue;

                long cx = anchor.Extent?.Cx?.Value ?? OpenXmlHelpers.PointsToEmu(200);
                long cy = anchor.Extent?.Cy?.Value ?? OpenXmlHelpers.PointsToEmu(150);
                ClampDimensionsToPageBody(ref cx, ref cy, captionReserveEmu, metrics);
                ScaleGraphicContentsToFit(graphic, cx, cy);

                var newInline = new DW.Inline(
                    new DW.Extent { Cx = cx, Cy = cy },
                    new DW.EffectExtent { LeftEdge = 0L, TopEdge = 0L, RightEdge = 0L, BottomEdge = 0L },
                    new DW.DocProperties { Id = nextDrawingId++, Name = anchor.GetFirstChild<DW.DocProperties>()?.Name?.Value ?? $"Figure {nextDrawingId}" },
                    new DW.NonVisualGraphicFrameDrawingProperties(new A.GraphicFrameLocks { NoChangeAspect = true }),
                    (A.Graphic)graphic.CloneNode(true))
                {
                    DistanceFromTop = 0U,
                    DistanceFromBottom = 0U,
                    DistanceFromLeft = 0U,
                    DistanceFromRight = 0U
                };

                var newDrawing = new Drawing(newInline);
                if (d.Parent is AlternateContentChoice choice && choice.Parent is AlternateContent ac)
                {
                    ac.InsertBeforeSelf(newDrawing);
                    ac.Remove();
                }
                else
                {
                    d.InsertBeforeSelf(newDrawing);
                    d.Remove();
                }

                if (hasBodyText && newDrawing.Parent is Run hostRun)
                {
                    var extractedRun = new Run((Drawing)newDrawing.CloneNode(true));
                    hostRun.Remove();
                    var newFigPara = new Paragraph(
                        new ParagraphProperties
                        {
                            ParagraphStyleId = new ParagraphStyleId { Val = "Normal" },
                            SpacingBetweenLines = new SpacingBetweenLines { Line = "240", LineRule = LineSpacingRuleValues.Auto },
                            Indentation = new Indentation { Left = "0", LeftChars = 0, FirstLine = "0", FirstLineChars = 0 },
                            Justification = new Justification { Val = OpenXmlHelpers.ParseJustification(cfg.Alignment) }
                        },
                        extractedRun);

                    if (originalOffsetEmu > 0)
                        p.InsertAfterSelf(newFigPara);
                    else
                        p.InsertBeforeSelf(newFigPara);

                    effectiveFigurePara = newFigPara;
                }
                else
                {
                    var pPr = p.ParagraphProperties ?? p.PrependChild(new ParagraphProperties());
                    if (pPr.SpacingBetweenLines?.LineRule?.Value == LineSpacingRuleValues.Exact)
                    {
                        pPr.SpacingBetweenLines.Line = "240";
                        pPr.SpacingBetweenLines.LineRule = LineSpacingRuleValues.Auto;
                    }
                    pPr.Indentation = new Indentation { Left = "0", LeftChars = 0, FirstLine = "0", FirstLineChars = 0 };
                    pPr.Justification = new Justification { Val = OpenXmlHelpers.ParseJustification(cfg.Alignment) };
                }
                changed = true;
            }
            else
            {
                // Multi-anchor collage or narrow side-wrapped figure: keep floating but convert wrapNone -> wrapTopBottom and clamp to footer
                var wrapNone = anchor.GetFirstChild<DW.WrapNone>();
                if (wrapNone is not null)
                {
                    wrapNone.InsertBeforeSelf(new DW.WrapTopBottom());
                    wrapNone.Remove();
                    changed = true;
                }
                if (anchor.BehindDoc?.Value == true)
                {
                    anchor.BehindDoc = false;
                    changed = true;
                }
                if (anchor.AllowOverlap?.Value != false)
                {
                    anchor.AllowOverlap = false;
                    changed = true;
                }
                if (ClampInlineOrAnchorExtent(anchor.Extent, anchor.GetFirstChild<A.Graphic>(), captionReserveEmu, metrics))
                    changed = true;

                long finalCy = anchor.Extent?.Cy?.Value ?? OpenXmlHelpers.PointsToEmu(150);
                if (ClampAnchorVerticalPositionToBody(anchor, finalCy, metrics))
                    changed = true;
            }
        }

        // 2. Handle Legacy VML <w:pict> elements
        foreach (var pict in p.Descendants<Picture>().ToList())
        {
            if (pict.Ancestors<AlternateContentFallback>().Any()) continue;
            if (pict.Ancestors<Paragraph>().FirstOrDefault() != p) continue;

            bool convertedThisPict = false;
            foreach (var vmlEl in pict.ChildElements.Where(c => c is Vml.Shape or Vml.Group).ToList())
            {
                string style = vmlEl switch
                {
                    Vml.Shape s => s.Style?.Value ?? "",
                    Vml.Group g => g.Style?.Value ?? "",
                    _ => ""
                };
                if (!style.Contains("position:absolute", StringComparison.OrdinalIgnoreCase))
                    continue;

                if (convertSingleAnchorToInline)
                {
                    string cleanedStyle = StripAbsolutePositionFromCss(style, metrics);
                    if (vmlEl is Vml.Shape vs) vs.Style = cleanedStyle;
                    else if (vmlEl is Vml.Group vg) vg.Style = cleanedStyle;

                    foreach (var w in vmlEl.ChildElements.Where(c => c.LocalName == "wrap").ToList())
                        w.Remove();

                    convertedThisPict = true;
                    changed = true;
                }
                else
                {
                    if (Regex.IsMatch(style, @"z-index\s*:\s*-[0-9]+", RegexOptions.IgnoreCase))
                    {
                        string updatedStyle = Regex.Replace(style, @"z-index\s*:\s*-[0-9]+", "z-index:1", RegexOptions.IgnoreCase);
                        if (vmlEl is Vml.Shape vs) vs.Style = updatedStyle;
                        else if (vmlEl is Vml.Group vg) vg.Style = updatedStyle;
                        changed = true;
                    }

                    var wrapEl = vmlEl.ChildElements.FirstOrDefault(c => c.LocalName == "wrap");
                    if (wrapEl is null)
                    {
                        vmlEl.AppendChild(new VmlWord.TextWrap { Type = VmlWord.WrapValues.TopAndBottom });
                        changed = true;
                    }
                    else if (wrapEl is VmlWord.TextWrap tw && tw.Type?.Value == VmlWord.WrapValues.None)
                    {
                        tw.Type = VmlWord.WrapValues.TopAndBottom;
                        changed = true;
                    }
                }
            }

            if (convertedThisPict && hasBodyText && pict.Parent is Run pictRun)
            {
                var extractedRun = new Run((Picture)pict.CloneNode(true));
                pictRun.Remove();
                var newFigPara = new Paragraph(
                    new ParagraphProperties
                    {
                        ParagraphStyleId = new ParagraphStyleId { Val = "Normal" },
                        SpacingBetweenLines = new SpacingBetweenLines { Line = "240", LineRule = LineSpacingRuleValues.Auto },
                        Indentation = new Indentation { Left = "0", LeftChars = 0, FirstLine = "0", FirstLineChars = 0 },
                        Justification = new Justification { Val = OpenXmlHelpers.ParseJustification(cfg.Alignment) }
                    },
                    extractedRun);
                p.InsertBeforeSelf(newFigPara);
                effectiveFigurePara = newFigPara;
            }
        }

        return changed;
    }

    public static void ClampDimensionsToPageBody(ref long cx, ref long cy, long extraHeightEmu, SectionPageMetrics metrics)
    {
        if (cx <= 0 || cy <= 0) return;
        long maxAllowedCy = Math.Max(OpenXmlHelpers.PointsToEmu(60.0), metrics.MaxBodyHeightEmu - extraHeightEmu);
        long maxAllowedCx = Math.Max(OpenXmlHelpers.PointsToEmu(60.0), metrics.MaxBodyWidthEmu);

        double scaleW = cx > maxAllowedCx ? maxAllowedCx / (double)cx : 1.0;
        double scaleH = cy > maxAllowedCy ? maxAllowedCy / (double)cy : 1.0;
        double scale = Math.Min(scaleW, scaleH);
        if (scale < 0.999)
        {
            cx = (long)Math.Floor(cx * scale);
            cy = (long)Math.Floor(cy * scale);
        }
    }

    private static bool ClampInlineOrAnchorExtent(DW.Extent? extent, A.Graphic? graphic, long extraHeightEmu, SectionPageMetrics metrics)
    {
        if (extent?.Cx?.Value is not long cx || extent.Cy?.Value is not long cy || cx <= 0 || cy <= 0)
            return false;

        long origCx = cx, origCy = cy;
        ClampDimensionsToPageBody(ref cx, ref cy, extraHeightEmu, metrics);
        if (cx == origCx && cy == origCy) return false;

        extent.Cx = cx;
        extent.Cy = cy;
        if (graphic is not null)
            ScaleGraphicContentsToFit(graphic, cx, cy);
        return true;
    }

    private static void ScaleGraphicContentsToFit(A.Graphic graphic, long targetCx, long targetCy)
    {
        var gd = graphic.GetFirstChild<A.GraphicData>();
        if (gd is null) return;

        if (gd.GetFirstChild<PIC.Picture>() is { } pic && pic.ShapeProperties?.Transform2D?.Extents is { } picExt)
        {
            picExt.Cx = targetCx;
            picExt.Cy = targetCy;
        }
        else if (gd.GetFirstChild<WPS.WordprocessingShape>() is { } wps && wps.GetFirstChild<WPS.ShapeProperties>()?.GetFirstChild<A.Transform2D>()?.Extents is { } sExt)
        {
            sExt.Cx = targetCx;
            sExt.Cy = targetCy;
        }
        else if (gd.GetFirstChild<WPG.WordprocessingGroup>() is { } wgp && wgp.GroupShapeProperties?.TransformGroup?.Extents is { } gExt)
        {
            gExt.Cx = targetCx;
            gExt.Cy = targetCy;
        }
    }

    private static bool ClampAnchorVerticalPositionToBody(DW.Anchor anchor, long cyEmu, SectionPageMetrics metrics)
    {
        var vPos = anchor.VerticalPosition;
        if (vPos is null) return false;

        bool changed = false;
        var rel = vPos.RelativeFrom?.Value;
        if (rel == DW.VerticalRelativePositionValues.Line)
        {
            vPos.RelativeFrom = DW.VerticalRelativePositionValues.Paragraph;
            rel = DW.VerticalRelativePositionValues.Paragraph;
            changed = true;
        }

        if (vPos.PositionOffset?.Text is not { } offText ||
            !long.TryParse(offText.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out long offsetEmu))
        {
            return changed;
        }

        if (rel == DW.VerticalRelativePositionValues.Page)
        {
            long maxBottom = metrics.PageHeightEmu - metrics.EffectiveBottomReserveEmu;
            long maxOffset = Math.Max(metrics.TopMarginEmu, maxBottom - cyEmu);
            if (offsetEmu > maxOffset)
            {
                vPos.PositionOffset.Text = maxOffset.ToString(CultureInfo.InvariantCulture);
                changed = true;
            }
        }
        else if (rel == DW.VerticalRelativePositionValues.Margin ||
                 rel == DW.VerticalRelativePositionValues.TopMargin)
        {
            long maxOffset = Math.Max(0L, metrics.MaxBodyHeightEmu - cyEmu);
            if (offsetEmu > maxOffset)
            {
                vPos.PositionOffset.Text = maxOffset.ToString(CultureInfo.InvariantCulture);
                changed = true;
            }
        }
        else if (rel == DW.VerticalRelativePositionValues.Paragraph && offsetEmu > 0)
        {
            vPos.PositionOffset.Text = "0";
            changed = true;
        }

        return changed;
    }

    private static string StripAbsolutePositionFromCss(string style, SectionPageMetrics metrics)
    {
        var parts = style.Split(';', StringSplitOptions.RemoveEmptyEntries);
        var kept = new List<string>();
        double wPt = 0, hPt = 0;

        foreach (var part in parts)
        {
            int colon = part.IndexOf(':');
            if (colon <= 0) continue;
            string key = part[..colon].Trim().ToLowerInvariant();
            string val = part[(colon + 1)..].Trim();

            if (key is "position" or "margin-left" or "margin-top" or "left" or "top" or "z-index" ||
                key.StartsWith("mso-position", StringComparison.Ordinal))
            {
                continue;
            }

            if (key == "width" && TryParsePt(val, out double w)) wPt = w;
            if (key == "height" && TryParsePt(val, out double h)) hPt = h;
            kept.Add($"{key}:{val}");
        }

        if (wPt > 0 && hPt > 0)
        {
            long cx = OpenXmlHelpers.PointsToEmu(wPt);
            long cy = OpenXmlHelpers.PointsToEmu(hPt);
            long origCx = cx, origCy = cy;
            ClampDimensionsToPageBody(ref cx, ref cy, 0L, metrics);
            if (cx != origCx || cy != origCy)
            {
                for (int i = 0; i < kept.Count; i++)
                {
                    if (kept[i].StartsWith("width:", StringComparison.Ordinal))
                        kept[i] = string.Create(CultureInfo.InvariantCulture, $"width:{OpenXmlHelpers.EmuToPoints(cx):0.##}pt");
                    else if (kept[i].StartsWith("height:", StringComparison.Ordinal))
                        kept[i] = string.Create(CultureInfo.InvariantCulture, $"height:{OpenXmlHelpers.EmuToPoints(cy):0.##}pt");
                }
            }
        }

        return string.Join(";", kept);
    }

    private static bool TryParsePt(string val, out double pt)
    {
        pt = 0;
        var m = Regex.Match(val, @"^([0-9.]+)\s*(pt|in|cm|mm|px)?$", RegexOptions.IgnoreCase);
        if (!m.Success || !double.TryParse(m.Groups[1].Value, NumberStyles.Float, CultureInfo.InvariantCulture, out double v))
            return false;
        pt = m.Groups[2].Value.ToLowerInvariant() switch
        {
            "in" => v * 72.0,
            "cm" => v * 28.3465,
            "mm" => v * 2.83465,
            "px" => v * 0.75,
            _ => v
        };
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
        FindTargetDrawingContainer(Paragraph figPara, double minWidthPt = 50.0, double minHeightPt = 50.0)
    {
        foreach (var d in figPara.Descendants<Drawing>())
        {
            if (d.Ancestors<AlternateContentFallback>().Any()) continue;
            if (d.Ancestors<Paragraph>().FirstOrDefault() != figPara) continue;

            if (ExtractDrawingContainer(d, minWidthPt, minHeightPt) is { } match)
                return match;
        }
        return null;
    }

    private static (Drawing Drawing, DW.Inline? Inline, DW.Anchor? Anchor, A.Graphic Graphic, A.GraphicData GraphicData, long Cx, long Cy)?
        ExtractDrawingContainer(Drawing d, double minWidthPt, double minHeightPt)
    {
        long minCx = OpenXmlHelpers.PointsToEmu(minWidthPt);
        long minCy = OpenXmlHelpers.PointsToEmu(minHeightPt);

        if (d.GetFirstChild<DW.Inline>() is { } inline &&
            inline.Extent?.Cx?.Value is long icx and > 0 &&
            inline.Extent?.Cy?.Value is long icy and > 0 &&
            icx >= minCx && icy >= minCy &&
            inline.GetFirstChild<A.Graphic>() is { } ig &&
            ig.GetFirstChild<A.GraphicData>() is { } igd &&
            IsSupportedGroupableGraphicData(igd))
        {
            return (d, inline, null, ig, igd, icx, icy);
        }

        if (d.GetFirstChild<DW.Anchor>() is { } anchor &&
            anchor.Extent?.Cx?.Value is long acx and > 0 &&
            anchor.Extent?.Cy?.Value is long acy and > 0 &&
            acx >= minCx && acy >= minCy &&
            anchor.GetFirstChild<A.Graphic>() is { } ag &&
            ag.GetFirstChild<A.GraphicData>() is { } agd &&
            IsSupportedGroupableGraphicData(agd))
        {
            return (d, null, anchor, ag, agd, acx, acy);
        }

        return null;
    }

    private static bool CanUpgradeSimpleVmlPicture(Paragraph figPara, Picture pict)
    {
        if (pict.Ancestors<EmbeddedObject>().Any()) return false;
        var shapes = pict.Elements<Vml.Shape>().ToList();
        if (shapes.Count != 1) return false;
        var shape = shapes[0];
        if (shape.Descendants<Vml.TextBox>().Any()) return false;
        var imgData = shape.GetFirstChild<Vml.ImageData>();
        var relId = imgData?.RelationshipId?.Value;
        if (string.IsNullOrEmpty(relId)) return false;

        var part = figPara.Ancestors<Document>().FirstOrDefault()?.MainDocumentPart;
        if (part is null || !part.TryGetPartById(relId, out _)) return false;

        string style = shape.Style?.Value ?? "";
        var (wPt, hPt) = ParseVmlStylePt(style);
        return wPt > 0 && hPt > 0;
    }

    private static bool TryUpgradeSimpleVmlPictureToInlineDrawing(
        Paragraph figPara,
        Picture pict,
        SectionPageMetrics metrics,
        ref uint nextDrawingId,
        out Drawing? upgradedDrawing)
    {
        upgradedDrawing = null;
        if (!CanUpgradeSimpleVmlPicture(figPara, pict)) return false;

        var shape = pict.Elements<Vml.Shape>().First();
        var relId = shape.GetFirstChild<Vml.ImageData>()!.RelationshipId!.Value!;
        var (wPt, hPt) = ParseVmlStylePt(shape.Style?.Value ?? "");
        long cx = OpenXmlHelpers.PointsToEmu(wPt);
        long cy = OpenXmlHelpers.PointsToEmu(hPt);
        ClampDimensionsToPageBody(ref cx, ref cy, 0L, metrics);

        uint docPrId = nextDrawingId++;
        uint picId = nextDrawingId++;
        var pic = new PIC.Picture(
            new PIC.NonVisualPictureProperties(
                new PIC.NonVisualDrawingProperties { Id = picId, Name = $"Picture {picId}" },
                new PIC.NonVisualPictureDrawingProperties()),
            new PIC.BlipFill(
                new A.Blip { Embed = relId },
                new A.Stretch(new A.FillRectangle())),
            new PIC.ShapeProperties(
                new A.Transform2D(
                    new A.Offset { X = 0L, Y = 0L },
                    new A.Extents { Cx = cx, Cy = cy }),
                new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle }));

        var inline = new DW.Inline(
            new DW.Extent { Cx = cx, Cy = cy },
            new DW.EffectExtent { LeftEdge = 0L, TopEdge = 0L, RightEdge = 0L, BottomEdge = 0L },
            new DW.DocProperties { Id = docPrId, Name = $"Figure {docPrId}" },
            new DW.NonVisualGraphicFrameDrawingProperties(new A.GraphicFrameLocks { NoChangeAspect = true }),
            new A.Graphic(new A.GraphicData(pic) { Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture" }))
        {
            DistanceFromTop = 0U,
            DistanceFromBottom = 0U,
            DistanceFromLeft = 0U,
            DistanceFromRight = 0U
        };

        upgradedDrawing = new Drawing(inline);
        if (pict.Parent is AlternateContentFallback && pict.Parent.Parent is AlternateContent ac)
        {
            ac.InsertBeforeSelf(upgradedDrawing);
            ac.Remove();
        }
        else
        {
            pict.InsertBeforeSelf(upgradedDrawing);
            pict.Remove();
        }
        return true;
    }

    private static (double wPt, double hPt) ParseVmlStylePt(string style)
    {
        double w = 0, h = 0;
        foreach (var part in style.Split(';', StringSplitOptions.RemoveEmptyEntries))
        {
            int colon = part.IndexOf(':');
            if (colon <= 0) continue;
            string key = part[..colon].Trim().ToLowerInvariant();
            string val = part[(colon + 1)..].Trim();
            if (key == "width" && TryParsePt(val, out double pw)) w = pw;
            else if (key == "height" && TryParsePt(val, out double ph)) h = ph;
        }
        return (w, h);
    }

    private static bool IsSupportedGroupableGraphicData(A.GraphicData gd) =>
        gd.GetFirstChild<PIC.Picture>() is not null ||
        gd.GetFirstChild<WPS.WordprocessingShape>() is not null ||
        gd.GetFirstChild<WPG.WordprocessingGroup>() is not null;
}
