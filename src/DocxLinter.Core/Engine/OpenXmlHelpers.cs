using System.Globalization;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxLinter.Core.Models;
using DrawingML = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using MathML = DocumentFormat.OpenXml.Math;
using Vml = DocumentFormat.OpenXml.Vml;

namespace DocxLinter.Core.Engine;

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
    public bool HasSideWrapFloatingDrawing { get; init; }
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

    public static int PointsToTwips(double pt) => (int)Math.Round(pt * 20.0);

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
        bool hasSideWrap = false;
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
                double cyPt = anchor.Extent?.Cy?.HasValue == true ? EmuToPoints(anchor.Extent.Cy.Value) : 0;
                if (anchor.Extent?.Cx?.HasValue == true)
                    maxW = Math.Max(maxW, EmuToPoints(anchor.Extent.Cx.Value));
                maxH = Math.Max(maxH, cyPt);

                bool behind = anchor.BehindDoc?.Value == true;
                if (behind) hasBehindDocDrawing = true;

                bool hasWrapNone = anchor.GetFirstChild<DrawingML.WrapNone>() is not null;
                bool isSideWrap = anchor.GetFirstChild<DrawingML.WrapSquare>() is not null ||
                                  anchor.GetFirstChild<DrawingML.WrapTight>() is not null ||
                                  anchor.GetFirstChild<DrawingML.WrapThrough>() is not null;
                bool hasExplicitWrap = isSideWrap || anchor.GetFirstChild<DrawingML.WrapTopBottom>() is not null;

                if (isSideWrap)
                {
                    hasSideWrap = true;
                }

                if (hasWrapNone || (behind && !hasExplicitWrap) || isSideWrap)
                {
                    if (hasWrapNone || (behind && !hasExplicitWrap))
                        hasBehindTextOrNoWrap = true;

                    var vPos = anchor.VerticalPosition;
                    var relFrom = vPos?.RelativeFrom?.Value;
                    bool isParaOrLine = relFrom == DrawingML.VerticalRelativePositionValues.Paragraph ||
                                        relFrom == DrawingML.VerticalRelativePositionValues.Line;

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
            if (pict.Ancestors<Paragraph>().FirstOrDefault() != p) continue;
            hasDrawing = true;
            foreach (var shape in pict.Descendants<Vml.Shape>())
            {
                var style = shape.Style?.Value ?? "";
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
                    if (Regex.IsMatch(style, @"z-index\s*:\s*-[0-9]+", RegexOptions.IgnoreCase))
                        hasBehindDocDrawing = true;

                    var wrapEl = shape.ChildElements.FirstOrDefault(c => c.LocalName == "wrap");
                    var wrapType = wrapEl?.GetAttributes().FirstOrDefault(a => a.LocalName == "type").Value;
                    bool isVmlSideWrap = wrapType is not null &&
                                         (wrapType.Equals("square", StringComparison.OrdinalIgnoreCase) ||
                                          wrapType.Equals("tight", StringComparison.OrdinalIgnoreCase) ||
                                          wrapType.Equals("through", StringComparison.OrdinalIgnoreCase));
                    bool hasActiveWrap = isVmlSideWrap ||
                                         (wrapType is not null && wrapType.Equals("topAndBottom", StringComparison.OrdinalIgnoreCase));
                    if (isVmlSideWrap)
                    {
                        hasSideWrap = true;
                        floatingPageOrMarginV = true;
                        floatingBottomPt = Math.Max(floatingBottomPt, h);
                    }
                    else if (!hasActiveWrap)
                    {
                        hasBehindTextOrNoWrap = true;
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

        bool isInsideTable = p.Ancestors<Table>().Any();
        bool isInsideTextBox = p.Ancestors<TextBoxContent>().Any();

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
            HasSideWrapFloatingDrawing = hasSideWrap,
            FloatingTopOffsetPt = floatingTopPt,
            FloatingBottomOffsetPt = floatingBottomPt,
            FloatingIsPageOrMarginRelativeV = floatingPageOrMarginV,
            MaxImageWidthPt = maxW,
            MaxImageHeightPt = maxH,
            IsInsideTable = isInsideTable,
            IsInsideTextBox = isInsideTextBox
        };
    }

    public static FloatingLayoutZones AnalyzeFloatingZones(
        IReadOnlyList<Paragraph> paragraphs,
        IReadOnlyList<EffectiveParagraphStyle> styles,
        IReadOnlyList<ParagraphProtectionInfo> protections,
        FiguresRuleConfig? figConfig = null)
    {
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

        for (int i = 0; i < n; i++)
        {
            var prot = protections[i];
            if ((!prot.HasBehindTextOrNoWrapDrawing && !prot.HasSideWrapFloatingDrawing) || prot.IsFullPageBackgroundDrawing)
                continue;

            inZone[i] = true;

            // Downward zone & spacer detection
            double requiredDownPt = Math.Max(prot.FloatingBottomOffsetPt, prot.MaxImageHeightPt);
            if (prot.FloatingIsPageOrMarginRelativeV)
            {
                // Page/margin-relative anchor: protect spacer/formatted paragraphs on the same page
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

            if (prot.HasSideWrapFloatingDrawing && !prot.HasBehindTextOrNoWrapDrawing)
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

            if (prot.HasBehindTextOrNoWrapDrawing &&
                figConfig is not null &&
                prot.IsQualifyingFigure(figConfig.MinImageWidthPt, figConfig.MinImageHeightPt))
            {
                bool hasOverlapRisk = hasTextBesidesDrawing[i];
                if (!hasOverlapRisk)
                {
                    for (int j = i + 1; j < n; j++)
                    {
                        if (protections[j].HasPageBreak || paragraphs[j].ParagraphProperties?.SectionProperties is not null)
                            break;
                        if (!isEmpty[j])
                        {
                            hasOverlapRisk = true;
                            break;
                        }
                    }
                }

                if ((hasOverlapRisk || figConfig.AutoAddMissingCaption) &&
                    clearancePt < requiredDownPt * 0.65)
                {
                    zones.ParagraphsNeedingWrapConversion.Add(i);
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
