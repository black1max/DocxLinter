using System.Globalization;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxLinter.Core.Models;
using A = DocumentFormat.OpenXml.Drawing;
using DrawingML = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using MathML = DocumentFormat.OpenXml.Math;
using PIC = DocumentFormat.OpenXml.Drawing.Pictures;
using Vml = DocumentFormat.OpenXml.Vml;
using WPS = DocumentFormat.OpenXml.Office2010.Word.DrawingShape;

namespace DocxLinter.Core.Engine;

public sealed class SectionPageMetrics
{
    public long PageWidthEmu { get; init; }
    public long PageHeightEmu { get; init; }
    public long TopMarginEmu { get; init; }
    public long EffectiveBottomReserveEmu { get; init; }
    public long MaxBodyWidthEmu { get; init; }
    public long MaxBodyHeightEmu { get; init; }

    public double MaxBodyWidthPt => MaxBodyWidthEmu / 12700.0;
    public double MaxBodyHeightPt => MaxBodyHeightEmu / 12700.0;

    public static SectionPageMetrics DefaultA4() => new()
    {
        PageWidthEmu = 11906L * 635L,
        PageHeightEmu = 16838L * 635L,
        TopMarginEmu = 1985L * 635L,
        EffectiveBottomReserveEmu = 1901L * 635L,
        MaxBodyWidthEmu = 8504L * 635L,
        MaxBodyHeightEmu = 12952L * 635L
    };
}

public sealed class ParagraphProtectionInfo
{
    public bool HasMath { get; init; }
    public bool HasTocField { get; init; }
    public bool HasPageBreak { get; init; }
    public bool HasDrawing { get; init; }
    public bool HasInlineDrawing { get; init; }
    public bool HasFloatingDrawing { get; init; }
    public bool HasBehindDocDrawing { get; init; }
    public bool HasBehindTextOrNoWrapDrawing { get; init; }
    public bool HasFrontNoWrapDrawing { get; init; }
    public bool HasTopBottomWrapDrawing { get; init; }
    public bool HasSideWrapFloatingDrawing { get; init; }
    public int FloatingAnchorCount { get; init; }
    public bool IsTransparentOverlayOnly { get; init; }
    public long MaxPageRelativeBottomEmu { get; init; }
    public long MaxMarginRelativeBottomEmu { get; init; }
    public double FloatingTopOffsetPt { get; init; }
    public double FloatingBottomOffsetPt { get; init; }
    public bool FloatingIsPageOrMarginRelativeV { get; init; }
    public double MaxImageWidthPt { get; init; }
    public double MaxImageHeightPt { get; init; }
    public bool IsInsideTable { get; init; }
    public bool IsInsideTextBox { get; init; }

    public bool IsProtectedFromAutoFix => HasMath || HasTocField || HasPageBreak;

    public bool IsFullPageBackgroundDrawing =>
        HasBehindDocDrawing && MaxImageWidthPt >= 420.0 && MaxImageHeightPt >= 550.0;

    public bool IsQualifyingFigure(double minWidthPt, double minHeightPt) =>
        HasDrawing && !IsFullPageBackgroundDrawing && MaxImageWidthPt >= minWidthPt && MaxImageHeightPt >= minHeightPt;
}

public sealed class FloatingLayoutZones
{
    public bool[] IsInFloatingNoWrapZone { get; init; } = [];
    public Dictionary<int, int> LastSpacerParagraphIndexBelow { get; } = [];
    public Dictionary<int, double> AvailableClearanceBelowPt { get; } = [];
    public HashSet<int> ParagraphsNeedingWrapConversion { get; } = [];
    public Dictionary<int, int> LastSideWrapSpanParagraphIndexBelow { get; } = [];
    public HashSet<int> SideWrapParagraphsNeedingClearBreak { get; } = [];
}

public static class OpenXmlHelpers
{
    public static double EmuToPoints(long emu) => emu / 12700.0;

    public static long PointsToEmu(double pt) => (long)Math.Round(pt * 12700.0);

    public static int PointsToTwips(double pt) => (int)Math.Round(pt * 20.0);

    public static SectionPageMetrics ResolveSectionPageMetrics(MainDocumentPart? mainPart)
    {
        if (mainPart?.Document?.Body is not { } body)
            return SectionPageMetrics.DefaultA4();

        var sectPr = body.Elements<SectionProperties>().LastOrDefault()
                     ?? body.Descendants<SectionProperties>().LastOrDefault();

        int pageW = (int)(sectPr?.GetFirstChild<PageSize>()?.Width?.Value ?? 11906U);
        int pageH = (int)(sectPr?.GetFirstChild<PageSize>()?.Height?.Value ?? 16838U);
        var pm = sectPr?.GetFirstChild<PageMargin>();
        int topM = pm?.Top?.Value ?? 1985;
        int bottomM = pm?.Bottom?.Value ?? 1701;
        int leftM = (int)(pm?.Left?.Value ?? 1701U);
        int rightM = (int)(pm?.Right?.Value ?? 1701U);
        int footerDist = (int)(pm?.Footer?.Value ?? 992U);

        int maxFooterLines = 1;
        foreach (var fp in mainPart.FooterParts)
        {
            if (fp.Footer is null) continue;
            int lines = 0;
            foreach (var p in fp.Footer.Descendants<Paragraph>())
            {
                if (!IsEmptyParagraph(p))
                    lines++;
            }
            if (lines > maxFooterLines) maxFooterLines = lines;
        }

        int footerRequiredTwips = footerDist + maxFooterLines * 320 + 240;
        int effectiveBottomReserveTwips = Math.Max(bottomM, footerRequiredTwips) + 200;

        long maxBodyW = PointsToEmu(Math.Max(180.0, TwipsToPoints(pageW - leftM - rightM)));
        long maxBodyH = PointsToEmu(Math.Max(200.0, TwipsToPoints(pageH - topM - effectiveBottomReserveTwips)));

        return new SectionPageMetrics
        {
            PageWidthEmu = PointsToEmu(TwipsToPoints(pageW)),
            PageHeightEmu = PointsToEmu(TwipsToPoints(pageH)),
            TopMarginEmu = PointsToEmu(TwipsToPoints(topM)),
            EffectiveBottomReserveEmu = PointsToEmu(TwipsToPoints(effectiveBottomReserveTwips)),
            MaxBodyWidthEmu = maxBodyW,
            MaxBodyHeightEmu = maxBodyH
        };
    }

    public static double TwipsToPoints(int twips) => twips / 20.0;

    public static int CharsToTwips(int hundredthChars, double fontSizePt) =>
        (int)Math.Round((hundredthChars / 100.0) * (fontSizePt > 0 ? fontSizePt : 10.5) * 20.0);

    public static int TwipsToChars(int twips, double fontSizePt) =>
        fontSizePt > 0 ? (int)Math.Round((twips / (fontSizePt * 20.0)) * 100.0) : 0;

    public static string NormalizeDigits(string input)
    {
        if (string.IsNullOrEmpty(input)) return input;
        var chars = input.ToCharArray();
        for (int i = 0; i < chars.Length; i++)
        {
            if (chars[i] is >= '０' and <= '９')
            {
                chars[i] = (char)('0' + (chars[i] - '０'));
            }
            else if (chars[i] == '－')
            {
                chars[i] = '-';
            }
            else if (chars[i] == '．')
            {
                chars[i] = '.';
            }
        }
        return new string(chars);
    }

    public static string GetParagraphPlainText(Paragraph p)
    {
        // Only collect visible Text & TabChar whose nearest Paragraph ancestor is p (excludes nested txbxContent).
        var sb = new System.Text.StringBuilder();
        foreach (var child in p.Descendants())
        {
            switch (child)
            {
                case Text t when t.Ancestors<Paragraph>().FirstOrDefault() == p:
                    sb.Append(t.Text);
                    break;
                case TabChar tc when tc.Ancestors<Paragraph>().FirstOrDefault() == p:
                    sb.Append('\t');
                    break;
            }
        }
        return sb.ToString();
    }

    public static string GetTruncatedExcerpt(Paragraph p, int maxLen = 60)
    {
        var text = GetParagraphPlainText(p).Trim();
        if (text.Length <= maxLen) return text;
        return text[..maxLen] + "...";
    }

    public static bool IsEmptyParagraph(Paragraph p)
    {
        if (p.Descendants<Drawing>().Any() ||
            p.Descendants<Picture>().Any() ||
            p.Descendants<EmbeddedObject>().Any() ||
            p.Descendants<MathML.OfficeMath>().Any() ||
            p.Descendants<MathML.Paragraph>().Any() ||
            p.Descendants<Break>().Any() ||
            p.Descendants<FieldChar>().Any() ||
            p.Descendants<SimpleField>().Any())
        {
            return false;
        }

        foreach (var t in p.Descendants<Text>())
        {
            if (!string.IsNullOrWhiteSpace(t.Text))
            {
                return false;
            }
        }
        return true;
    }

    public static ParagraphProtectionInfo AnalyzeProtection(Paragraph p)
    {
        bool hasMath = p.Descendants<MathML.OfficeMath>().Any() ||
                       p.Descendants<MathML.Paragraph>().Any();

        bool hasTocField = false;
        foreach (var instr in p.Descendants<FieldCode>())
        {
            if (instr.Text.Contains("TOC", StringComparison.OrdinalIgnoreCase))
            {
                hasTocField = true;
                break;
            }
        }
        if (!hasTocField)
        {
            foreach (var sf in p.Descendants<SimpleField>())
            {
                if (sf.Instruction?.Value?.Contains("TOC", StringComparison.OrdinalIgnoreCase) == true)
                {
                    hasTocField = true;
                    break;
                }
            }
        }

        bool hasPageBreak = false;
        foreach (var br in p.Descendants<Break>())
        {
            if (br.Type?.Value == BreakValues.Page)
            {
                hasPageBreak = true;
                break;
            }
        }

        bool hasDrawing = false;
        bool hasInlineDrawing = false;
        bool hasFloatingDrawing = false;
        bool hasBehindDocDrawing = false;
        bool hasBehindTextOrNoWrap = false;
        bool hasFrontNoWrap = false;
        bool hasTopBottomWrap = false;
        bool hasSideWrap = false;
        int floatingAnchorCount = 0;
        bool anyOpaqueOrTextDrawing = false;
        bool anyShapePresent = false;
        long maxPageRelBottomEmu = 0;
        long maxMarginRelBottomEmu = 0;
        double floatingTopPt = 0;
        double floatingBottomPt = 0;
        bool floatingPageOrMarginV = false;
        double maxW = 0;
        double maxH = 0;

        foreach (var d in p.Descendants<Drawing>())
        {
            if (d.Ancestors<AlternateContentFallback>().Any()) continue;
            if (d.Ancestors<Paragraph>().FirstOrDefault() != p) continue;
            hasDrawing = true;

            if (d.Descendants<PIC.Picture>().Any() || d.Descendants<WPS.TextBoxInfo2>().Any())
            {
                anyOpaqueOrTextDrawing = true;
            }
            foreach (var wps in d.Descendants<WPS.WordprocessingShape>())
            {
                anyShapePresent = true;
                var spPr = wps.GetFirstChild<WPS.ShapeProperties>();
                if (spPr is null || spPr.GetFirstChild<A.NoFill>() is null)
                {
                    anyOpaqueOrTextDrawing = true;
                }
            }

            foreach (var inline in d.Descendants<DrawingML.Inline>())
            {
                hasInlineDrawing = true;
                if (inline.Extent?.Cx?.HasValue == true)
                    maxW = Math.Max(maxW, EmuToPoints(inline.Extent.Cx.Value));
                if (inline.Extent?.Cy?.HasValue == true)
                    maxH = Math.Max(maxH, EmuToPoints(inline.Extent.Cy.Value));
            }
            foreach (var anchor in d.Descendants<DrawingML.Anchor>())
            {
                hasFloatingDrawing = true;
                floatingAnchorCount++;
                long cyEmu = anchor.Extent?.Cy?.Value ?? 0L;
                double cyPt = EmuToPoints(cyEmu);
                if (anchor.Extent?.Cx?.HasValue == true)
                    maxW = Math.Max(maxW, EmuToPoints(anchor.Extent.Cx.Value));
                maxH = Math.Max(maxH, cyPt);

                bool behind = anchor.BehindDoc?.Value == true;
                if (behind) hasBehindDocDrawing = true;

                bool hasWrapNone = anchor.GetFirstChild<DrawingML.WrapNone>() is not null;
                bool isSideWrap = anchor.GetFirstChild<DrawingML.WrapSquare>() is not null ||
                                  anchor.GetFirstChild<DrawingML.WrapTight>() is not null ||
                                  anchor.GetFirstChild<DrawingML.WrapThrough>() is not null;
                bool isTopBottom = anchor.GetFirstChild<DrawingML.WrapTopBottom>() is not null;
                bool hasExplicitWrap = isSideWrap || isTopBottom;

                if (isSideWrap) hasSideWrap = true;
                if (isTopBottom) hasTopBottomWrap = true;

                var vPos = anchor.VerticalPosition;
                var relFrom = vPos?.RelativeFrom?.Value;
                bool isParaOrLine = relFrom == DrawingML.VerticalRelativePositionValues.Paragraph ||
                                    relFrom == DrawingML.VerticalRelativePositionValues.Line;

                if (vPos?.PositionOffset?.Text is { } rawOff &&
                    long.TryParse(rawOff.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out var rawOffsetEmu))
                {
                    if (relFrom == DrawingML.VerticalRelativePositionValues.Page)
                    {
                        maxPageRelBottomEmu = Math.Max(maxPageRelBottomEmu, rawOffsetEmu + cyEmu);
                    }
                    else if (relFrom == DrawingML.VerticalRelativePositionValues.Margin ||
                             relFrom == DrawingML.VerticalRelativePositionValues.TopMargin)
                    {
                        maxMarginRelBottomEmu = Math.Max(maxMarginRelBottomEmu, rawOffsetEmu + cyEmu);
                    }
                }

                if (hasWrapNone || (behind && !hasExplicitWrap) || isSideWrap || isTopBottom)
                {
                    if (hasWrapNone || (behind && !hasExplicitWrap))
                    {
                        hasBehindTextOrNoWrap = true;
                        if (!behind) hasFrontNoWrap = true;
                    }

                    if (isParaOrLine && vPos?.PositionOffset?.Text is { } offsetText &&
                        long.TryParse(offsetText.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out var posEmu))
                    {
                        double topPt = EmuToPoints(posEmu);
                        double botPt = topPt + cyPt;
                        floatingTopPt = Math.Min(floatingTopPt, topPt);
                        floatingBottomPt = Math.Max(floatingBottomPt, botPt);
                    }
                    else
                    {
                        floatingPageOrMarginV = true;
                        floatingBottomPt = Math.Max(floatingBottomPt, cyPt);
                    }
                }
            }
        }

        foreach (var pict in p.Descendants<Picture>())
        {
            if (pict.Ancestors<AlternateContentFallback>().Any()) continue;
            if (pict.Ancestors<EmbeddedObject>().Any()) continue;
            if (pict.Ancestors<Paragraph>().FirstOrDefault() != p) continue;
            hasDrawing = true;
            anyOpaqueOrTextDrawing = true;

            foreach (var vmlEl in pict.Descendants<OpenXmlElement>()
                         .Where(c => c is Vml.Shape or Vml.Group or Vml.Rectangle or Vml.RoundRectangle or Vml.Oval or Vml.ImageFile))
            {
                string style = vmlEl.GetAttributes().FirstOrDefault(a => a.LocalName == "style").Value ?? "";
                double w = 0, h = 0;
                if (!string.IsNullOrEmpty(style))
                {
                    (w, h) = ParseVmlDimensionsPt(style);
                    maxW = Math.Max(maxW, w);
                    maxH = Math.Max(maxH, h);
                }

                bool isAbs = style.Contains("position:absolute", StringComparison.OrdinalIgnoreCase);
                if (isAbs)
                {
                    hasFloatingDrawing = true;
                    floatingAnchorCount++;
                    bool isNegZ = Regex.IsMatch(style, @"z-index\s*:\s*-[0-9]+", RegexOptions.IgnoreCase);
                    if (isNegZ) hasBehindDocDrawing = true;

                    var wrapEl = vmlEl.ChildElements.FirstOrDefault(c => c.LocalName == "wrap");
                    var wrapType = wrapEl?.GetAttributes().FirstOrDefault(a => a.LocalName == "type").Value;
                    bool isVmlSideWrap = wrapType is not null &&
                                         (wrapType.Equals("square", StringComparison.OrdinalIgnoreCase) ||
                                          wrapType.Equals("tight", StringComparison.OrdinalIgnoreCase) ||
                                          wrapType.Equals("through", StringComparison.OrdinalIgnoreCase));
                    bool isVmlTopBottom = wrapType is not null && wrapType.Equals("topAndBottom", StringComparison.OrdinalIgnoreCase);
                    if (isVmlSideWrap)
                    {
                        hasSideWrap = true;
                        floatingPageOrMarginV = true;
                        floatingBottomPt = Math.Max(floatingBottomPt, h);
                    }
                    else if (isVmlTopBottom)
                    {
                        hasTopBottomWrap = true;
                        floatingPageOrMarginV = true;
                        floatingBottomPt = Math.Max(floatingBottomPt, h);
                    }
                    else
                    {
                        hasBehindTextOrNoWrap = true;
                        if (!isNegZ) hasFrontNoWrap = true;
                        floatingPageOrMarginV = true;
                        floatingBottomPt = Math.Max(floatingBottomPt, h);
                    }
                }
                else
                {
                    hasInlineDrawing = true;
                }
            }
        }

        foreach (var obj in p.Descendants<EmbeddedObject>())
        {
            if (obj.Ancestors<AlternateContentFallback>().Any()) continue;
            if (obj.Ancestors<Paragraph>().FirstOrDefault() != p) continue;
            hasDrawing = true;
            anyOpaqueOrTextDrawing = true;

            bool foundVmlSize = false;
            foreach (var vmlEl in obj.Descendants<OpenXmlElement>()
                         .Where(c => c is Vml.Shape or Vml.Group or Vml.Rectangle or Vml.RoundRectangle or Vml.Oval or Vml.ImageFile))
            {
                string style = vmlEl.GetAttributes().FirstOrDefault(a => a.LocalName == "style").Value ?? "";
                if (!string.IsNullOrEmpty(style))
                {
                    var (w, h) = ParseVmlDimensionsPt(style);
                    if (w > 0 && h > 0)
                    {
                        foundVmlSize = true;
                        maxW = Math.Max(maxW, w);
                        maxH = Math.Max(maxH, h);
                    }
                }
                if (style.Contains("position:absolute", StringComparison.OrdinalIgnoreCase))
                {
                    hasFloatingDrawing = true;
                    floatingAnchorCount++;
                    hasBehindTextOrNoWrap = true;
                }
                else
                {
                    hasInlineDrawing = true;
                }
            }
            if (!foundVmlSize)
            {
                hasInlineDrawing = true;
                maxW = Math.Max(maxW, 150.0);
                maxH = Math.Max(maxH, 100.0);
            }
        }

        bool isInsideTable = p.Ancestors<Table>().Any();
        bool isInsideTextBox = p.Ancestors<TextBoxContent>().Any();
        bool transparentOverlayOnly = anyShapePresent && !anyOpaqueOrTextDrawing && !hasInlineDrawing && !hasBehindDocDrawing;

        return new ParagraphProtectionInfo
        {
            HasMath = hasMath,
            HasTocField = hasTocField,
            HasPageBreak = hasPageBreak,
            HasDrawing = hasDrawing,
            HasInlineDrawing = hasInlineDrawing,
            HasFloatingDrawing = hasFloatingDrawing,
            HasBehindDocDrawing = hasBehindDocDrawing,
            HasBehindTextOrNoWrapDrawing = hasBehindTextOrNoWrap,
            HasFrontNoWrapDrawing = hasFrontNoWrap,
            HasTopBottomWrapDrawing = hasTopBottomWrap,
            HasSideWrapFloatingDrawing = hasSideWrap,
            FloatingAnchorCount = floatingAnchorCount,
            IsTransparentOverlayOnly = transparentOverlayOnly,
            MaxPageRelativeBottomEmu = maxPageRelBottomEmu,
            MaxMarginRelativeBottomEmu = maxMarginRelBottomEmu,
            FloatingTopOffsetPt = floatingTopPt,
            FloatingBottomOffsetPt = floatingBottomPt,
            FloatingIsPageOrMarginRelativeV = floatingPageOrMarginV,
            MaxImageWidthPt = maxW,
            MaxImageHeightPt = maxH,
            IsInsideTable = isInsideTable,
            IsInsideTextBox = isInsideTextBox
        };
    }

    public static List<OpenXmlElement> GetQualifyingFigureElements(Paragraph p, double minWidthPt, double minHeightPt)
    {
        var result = new List<OpenXmlElement>();
        foreach (var el in p.Descendants<OpenXmlElement>())
        {
            if (el is not (Drawing or Picture or EmbeddedObject)) continue;
            if (el.Ancestors<AlternateContentFallback>().Any()) continue;
            if (el.Ancestors<Paragraph>().FirstOrDefault() != p) continue;
            if (el is Picture && el.Ancestors<EmbeddedObject>().Any()) continue;

            if (el is Drawing d)
            {
                double wPt = 0, hPt = 0;
                bool isFullPageBg = false;

                if (d.GetFirstChild<DrawingML.Inline>() is { } inline)
                {
                    if (inline.Extent?.Cx?.HasValue == true) wPt = EmuToPoints(inline.Extent.Cx.Value);
                    if (inline.Extent?.Cy?.HasValue == true) hPt = EmuToPoints(inline.Extent.Cy.Value);
                }
                else if (d.GetFirstChild<DrawingML.Anchor>() is { } anchor)
                {
                    if (anchor.Extent?.Cx?.HasValue == true) wPt = EmuToPoints(anchor.Extent.Cx.Value);
                    if (anchor.Extent?.Cy?.HasValue == true) hPt = EmuToPoints(anchor.Extent.Cy.Value);
                    bool behind = anchor.BehindDoc?.Value == true;
                    isFullPageBg = behind && wPt >= 420.0 && hPt >= 550.0;
                }

                if (!isFullPageBg && wPt >= minWidthPt && hPt >= minHeightPt)
                    result.Add(d);
            }
            else if (el is Picture pict)
            {
                double maxW = 0, maxH = 0;
                bool anyNegZ = false;
                foreach (var vmlEl in pict.Descendants<OpenXmlElement>()
                             .Where(c => c is Vml.Shape or Vml.Group or Vml.Rectangle or Vml.RoundRectangle or Vml.Oval or Vml.ImageFile))
                {
                    string style = vmlEl.GetAttributes().FirstOrDefault(a => a.LocalName == "style").Value ?? "";
                    if (!string.IsNullOrEmpty(style))
                    {
                        var (w, h) = ParseVmlDimensionsPt(style);
                        maxW = Math.Max(maxW, w);
                        maxH = Math.Max(maxH, h);
                        if (style.Contains("position:absolute", StringComparison.OrdinalIgnoreCase) &&
                            Regex.IsMatch(style, @"z-index\s*:\s*-[0-9]+", RegexOptions.IgnoreCase))
                        {
                            anyNegZ = true;
                        }
                    }
                }
                bool isFullPageBg = anyNegZ && maxW >= 420.0 && maxH >= 550.0;
                if (!isFullPageBg && maxW >= minWidthPt && maxH >= minHeightPt)
                    result.Add(pict);
            }
            else if (el is EmbeddedObject obj)
            {
                double maxW = 0, maxH = 0;
                bool foundSize = false;
                foreach (var vmlEl in obj.Descendants<OpenXmlElement>()
                             .Where(c => c is Vml.Shape or Vml.Group or Vml.Rectangle or Vml.RoundRectangle or Vml.Oval or Vml.ImageFile))
                {
                    string style = vmlEl.GetAttributes().FirstOrDefault(a => a.LocalName == "style").Value ?? "";
                    if (!string.IsNullOrEmpty(style))
                    {
                        var (w, h) = ParseVmlDimensionsPt(style);
                        if (w > 0 && h > 0)
                        {
                            foundSize = true;
                            maxW = Math.Max(maxW, w);
                            maxH = Math.Max(maxH, h);
                        }
                    }
                }
                if (!foundSize) { maxW = 150.0; maxH = 100.0; }
                if (maxW >= minWidthPt && maxH >= minHeightPt)
                    result.Add(obj);
            }
        }
        return result;
    }

    public static FloatingLayoutZones AnalyzeFloatingZones(
        IReadOnlyList<Paragraph> paragraphs,
        IReadOnlyList<EffectiveParagraphStyle> styles,
        IReadOnlyList<ParagraphProtectionInfo> protections,
        FiguresRuleConfig? figConfig = null,
        SectionPageMetrics? pageMetrics = null)
    {
        var metrics = pageMetrics ?? SectionPageMetrics.DefaultA4();
        int n = paragraphs.Count;
        var inZone = new bool[n];
        var zones = new FloatingLayoutZones { IsInFloatingNoWrapZone = inZone };
        if (n == 0) return zones;

        var estHeights = new double[n];
        var isEmpty = new bool[n];
        var hasTextBesidesDrawing = new bool[n];

        for (int i = 0; i < n; i++)
        {
            isEmpty[i] = IsEmptyParagraph(paragraphs[i]);
            hasTextBesidesDrawing[i] = !string.IsNullOrWhiteSpace(GetParagraphPlainText(paragraphs[i]));
            double fontSize = styles[i].FontSizePt > 0 ? styles[i].FontSizePt : 10.5;
            double linePt = fontSize * 1.35;
            int lines = 1;
            if (!isEmpty[i])
            {
                int textLen = GetParagraphPlainText(paragraphs[i]).Length;
                lines = Math.Max(1, (int)Math.Ceiling(textLen / 40.0));
                int softBreaks = paragraphs[i].Descendants<Break>().Count(b => b.Type is null || b.Type.Value == BreakValues.TextWrapping);
                lines += softBreaks;
            }
            double beforePt = TwipsToPoints(styles[i].SpacingBeforeTwips ?? 0);
            double afterPt = TwipsToPoints(styles[i].SpacingAfterTwips ?? 0);
            estHeights[i] = linePt * lines + beforePt + afterPt;
        }

        double minW = figConfig?.MinImageWidthPt ?? 50.0;
        double minH = figConfig?.MinImageHeightPt ?? 50.0;
        bool willGroup = figConfig is not null && figConfig.GroupFigureWithCaption && figConfig.AutoFixGroupFigureWithCaption;
        long captionReserveEmu = willGroup ? PointsToEmu(30.0) : 0L;

        for (int i = 0; i < n; i++)
        {
            var prot = protections[i];
            if (!prot.HasDrawing || prot.IsFullPageBackgroundDrawing)
                continue;

            double requiredDownPt = Math.Max(prot.FloatingBottomOffsetPt, prot.MaxImageHeightPt);

            // Calculate consecutive empty spacer paragraphs immediately below i & available clearance
            double clearancePt = TwipsToPoints(styles[i].SpacingAfterTwips ?? 0);
            int lastSpacer = i;
            for (int j = i + 1; j < n; j++)
            {
                if (!isEmpty[j])
                {
                    clearancePt += TwipsToPoints(styles[j].SpacingBeforeTwips ?? 0);
                    break;
                }
                if (clearancePt > requiredDownPt + 36.0)
                    break;
                clearancePt += estHeights[j];
                lastSpacer = j;
            }

            zones.LastSpacerParagraphIndexBelow[i] = lastSpacer;
            zones.AvailableClearanceBelowPt[i] = clearancePt;

            bool isQualifying = prot.IsQualifyingFigure(minW, minH);
            bool frontNoWrapNeedsFix = prot.HasFrontNoWrapDrawing &&
                                       !prot.IsTransparentOverlayOnly &&
                                       (prot.MaxImageWidthPt >= minW || prot.MaxImageHeightPt >= minH);

            bool behindNeedsFix = prot.HasBehindDocDrawing &&
                                  prot.HasBehindTextOrNoWrapDrawing &&
                                  isQualifying &&
                                  (willGroup || hasTextBesidesDrawing[i] || clearancePt < requiredDownPt * 0.75);

            bool topBottomOrWideSideNeedsFix = isQualifying &&
                                               (prot.HasTopBottomWrapDrawing ||
                                                (prot.HasSideWrapFloatingDrawing && prot.MaxImageWidthPt >= metrics.MaxBodyWidthPt * 0.72));

            bool footerOrPageOverflow = PointsToEmu(prot.MaxImageHeightPt) + captionReserveEmu > metrics.MaxBodyHeightEmu ||
                                        prot.MaxPageRelativeBottomEmu > metrics.PageHeightEmu - metrics.EffectiveBottomReserveEmu ||
                                        prot.MaxMarginRelativeBottomEmu > metrics.MaxBodyHeightEmu ||
                                        (prot.HasSideWrapFloatingDrawing && prot.FloatingBottomOffsetPt > prot.MaxImageHeightPt + 4.0);

            bool needsConversion = (frontNoWrapNeedsFix || behindNeedsFix || topBottomOrWideSideNeedsFix || footerOrPageOverflow) &&
                                   (figConfig is null || figConfig.PreventBehindTextOverlap);

            if (needsConversion)
            {
                zones.ParagraphsNeedingWrapConversion.Add(i);
            }

            bool convertingSingleAnchorToInline = needsConversion &&
                                                  (figConfig?.AutoFixBehindTextOverlap ?? true) &&
                                                  prot.FloatingAnchorCount == 1 &&
                                                  (frontNoWrapNeedsFix || behindNeedsFix || topBottomOrWideSideNeedsFix);

            if (prot.HasSideWrapFloatingDrawing && !prot.HasBehindTextOrNoWrapDrawing && !convertingSingleAnchorToInline)
            {
                double wrapAccumPt = estHeights[i];
                int lastWrapPara = i;
                bool endedWithClearBreak = HasClearAllBreak(paragraphs[i]);

                if (!endedWithClearBreak)
                {
                    for (int j = i + 1; j < n && wrapAccumPt < requiredDownPt; j++)
                    {
                        if (protections[j].HasPageBreak ||
                            paragraphs[j].ParagraphProperties?.SectionProperties is not null ||
                            styles[j].HeadingLevel.HasValue ||
                            protections[j].HasDrawing)
                        {
                            break;
                        }
                        lastWrapPara = j;
                        wrapAccumPt += estHeights[j];
                        if (HasClearAllBreak(paragraphs[j]))
                        {
                            endedWithClearBreak = true;
                            break;
                        }
                    }
                }

                zones.LastSideWrapSpanParagraphIndexBelow[i] = lastWrapPara;
                if (wrapAccumPt < requiredDownPt && !endedWithClearBreak)
                {
                    zones.SideWrapParagraphsNeedingClearBreak.Add(i);
                }
            }

            // Protect spacer empty paragraphs ONLY if figure stays floating (not converted to inline)
            if ((prot.HasBehindTextOrNoWrapDrawing || prot.HasSideWrapFloatingDrawing) && !convertingSingleAnchorToInline)
            {
                inZone[i] = true;
                if (prot.FloatingIsPageOrMarginRelativeV)
                {
                    for (int j = i + 1; j < n && j <= i + 50; j++)
                    {
                        if (protections[j].HasPageBreak || paragraphs[j].ParagraphProperties?.SectionProperties is not null)
                            break;
                        if (isEmpty[j] ||
                            paragraphs[j].Descendants<Break>().Any(b => b.Type is null || b.Type.Value == BreakValues.TextWrapping) ||
                            styles[j].HasDirectSpacingOverride ||
                            styles[j].HasDirectIndentOverride)
                        {
                            inZone[j] = true;
                        }
                    }
                    for (int j = i - 1; j >= 0 && j >= i - 50; j--)
                    {
                        if (protections[j].HasPageBreak || paragraphs[j].ParagraphProperties?.SectionProperties is not null)
                            break;
                        if (isEmpty[j] || styles[j].HasDirectSpacingOverride || styles[j].HasDirectIndentOverride)
                            inZone[j] = true;
                    }
                }
                else
                {
                    double accumDown = 0;
                    for (int j = i + 1; j < n; j++)
                    {
                        if (protections[j].HasPageBreak || paragraphs[j].ParagraphProperties?.SectionProperties is not null)
                            break;
                        if (accumDown >= requiredDownPt + 24.0)
                            break;
                        inZone[j] = true;
                        accumDown += estHeights[j];
                    }

                    if (prot.FloatingTopOffsetPt < 0)
                    {
                        double requiredUpPt = -prot.FloatingTopOffsetPt;
                        double accumUp = 0;
                        for (int j = i - 1; j >= 0; j--)
                        {
                            if (protections[j].HasPageBreak || paragraphs[j].ParagraphProperties?.SectionProperties is not null)
                                break;
                            if (accumUp >= requiredUpPt + 24.0)
                                break;
                            inZone[j] = true;
                            accumUp += estHeights[j];
                        }
                    }
                }
            }
        }

        return zones;
    }

    private static bool HasClearAllBreak(Paragraph p) =>
        p.Descendants<Break>().Any(b =>
            (b.Type is null || b.Type.Value == BreakValues.TextWrapping) &&
            b.Clear?.Value is { } clr &&
            (clr == BreakTextRestartLocationValues.All || clr == BreakTextRestartLocationValues.Left || clr == BreakTextRestartLocationValues.Right));

    private static (double WidthPt, double HeightPt) ParseVmlDimensionsPt(string style)
    {
        double w = 0, h = 0;
        var wMatch = Regex.Match(style, @"width\s*:\s*([0-9.]+)(pt|in|cm|mm|px)?", RegexOptions.IgnoreCase);
        if (wMatch.Success && double.TryParse(wMatch.Groups[1].Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var wVal))
        {
            w = ConvertCssUnitToPt(wVal, wMatch.Groups[2].Value);
        }
        var hMatch = Regex.Match(style, @"height\s*:\s*([0-9.]+)(pt|in|cm|mm|px)?", RegexOptions.IgnoreCase);
        if (hMatch.Success && double.TryParse(hMatch.Groups[1].Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var hVal))
        {
            h = ConvertCssUnitToPt(hVal, hMatch.Groups[2].Value);
        }
        return (w, h);
    }

    private static double ConvertCssUnitToPt(double val, string unit) => unit.ToLowerInvariant() switch
    {
        "in" => val * 72.0,
        "cm" => val * 28.3465,
        "mm" => val * 2.83465,
        "px" => val * 0.75,
        _ => val
    };

    public static JustificationValues ParseJustification(string? alignment) =>
        alignment?.Trim().ToLowerInvariant() switch
        {
            "center" => JustificationValues.Center,
            "right" => JustificationValues.Right,
            "both" or "justify" => JustificationValues.Both,
            _ => JustificationValues.Left
        };

    public static string JustificationToString(JustificationValues? val)
    {
        if (val == JustificationValues.Center) return "Center";
        if (val == JustificationValues.Right) return "Right";
        if (val == JustificationValues.Both) return "Both";
        return "Left";
    }
}

public static class SettingsHelper
{
    private static readonly HashSet<string> TrailingSettingsElements = new(StringComparer.Ordinal)
    {
        "hdrShapeDefaults",
        "footnotePr",
        "endnotePr",
        "compat",
        "docVars",
        "rsids",
        "mathPr",
        "attachedSchema",
        "themeFontLang",
        "clrSchemeMapping",
        "shapeDefaults",
        "decimalSymbol",
        "listSeparator"
    };

    public static void EnableUpdateFieldsOnOpen(MainDocumentPart mainPart)
    {
        var settingsPart = mainPart.DocumentSettingsPart ?? mainPart.AddNewPart<DocumentSettingsPart>();
        settingsPart.Settings ??= new Settings();

        var existing = settingsPart.Settings.GetFirstChild<UpdateFieldsOnOpen>();
        if (existing is not null)
        {
            existing.Val = true;
            return;
        }

        var updateFields = new UpdateFieldsOnOpen { Val = true };
        OpenXmlElement? anchor = null;
        foreach (var child in settingsPart.Settings.ChildElements)
        {
            if (TrailingSettingsElements.Contains(child.LocalName) ||
                (child.NamespaceUri != null && child.NamespaceUri != settingsPart.Settings.NamespaceUri))
            {
                anchor = child;
                break;
            }
        }

        if (anchor is not null)
        {
            settingsPart.Settings.InsertBefore(updateFields, anchor);
        }
        else
        {
            settingsPart.Settings.AppendChild(updateFields);
        }
    }

    public static void DisableUpdateFieldsOnOpen(MainDocumentPart mainPart)
    {
        var settings = mainPart.DocumentSettingsPart?.Settings;
        if (settings is null) return;

        foreach (var uf in settings.Elements<UpdateFieldsOnOpen>().ToList())
        {
            uf.Remove();
        }
    }
}
