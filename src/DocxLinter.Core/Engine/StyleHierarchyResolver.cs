using System.Globalization;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxLinter.Core.Models;

namespace DocxLinter.Core.Engine;

public sealed class StyleHierarchyResolver
{
    private readonly Dictionary<string, Style> _stylesById = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, string> _canonicalToActualId = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, string> _actualIdToCanonical = new(StringComparer.OrdinalIgnoreCase);
    private readonly NumberingResolver _numbering;

    private readonly double _defaultFontSizePt = 10.5;
    private readonly string? _defaultFontName;
    private readonly int? _defaultSpacingBeforeTwips;
    private readonly int? _defaultSpacingAfterTwips;
    private readonly int? _defaultLineSpacingTwips;
    private readonly string _defaultLineRule = "auto";
    private readonly int _defaultLeftTwips;
    private readonly int? _defaultLeftChars;
    private readonly int _defaultRightTwips;
    private readonly int _defaultFirstLineTwips;
    private readonly int? _defaultFirstLineChars;
    private readonly int _defaultHangingTwips;

    public string? DefaultParagraphStyleId { get; }

    public StyleHierarchyResolver(MainDocumentPart? mainPart, NumberingResolver numbering)
    {
        _numbering = numbering;
        var styles = mainPart?.StyleDefinitionsPart?.Styles;
        if (styles is null) return;

        var docDefaults = styles.DocDefaults;
        if (docDefaults?.RunPropertiesDefault?.RunPropertiesBaseStyle is { } rDef)
        {
            if (int.TryParse(rDef.FontSize?.Val?.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var hp) && hp > 0)
            {
                _defaultFontSizePt = hp / 2.0;
            }
            _defaultFontName = rDef.RunFonts?.EastAsia?.Value ?? rDef.RunFonts?.Ascii?.Value;
        }

        if (docDefaults?.ParagraphPropertiesDefault?.ParagraphPropertiesBaseStyle is { } pDef)
        {
            if (pDef.SpacingBetweenLines is { } sp)
            {
                if (int.TryParse(sp.Before?.Value, out var sb)) _defaultSpacingBeforeTwips = sb;
                if (int.TryParse(sp.After?.Value, out var sa)) _defaultSpacingAfterTwips = sa;
                if (int.TryParse(sp.Line?.Value, out var sl)) _defaultLineSpacingTwips = sl;
                if (sp.LineRule?.Value is { } lr) _defaultLineRule = ParseLineRule(lr);
            }
            if (pDef.Indentation is { } ind)
            {
                ParseIndentation(ind, _defaultFontSizePt, out _defaultLeftTwips, out _defaultLeftChars,
                    out _defaultRightTwips, out _, out _defaultFirstLineTwips, out _defaultFirstLineChars,
                    out _defaultHangingTwips, out _);
            }
        }

        foreach (var style in styles.Elements<Style>())
        {
            var id = style.StyleId?.Value;
            if (string.IsNullOrEmpty(id)) continue;
            _stylesById[id] = style;

            if (style.Type?.Value == StyleValues.Paragraph && style.Default?.Value == true)
            {
                DefaultParagraphStyleId = id;
            }

            var canonical = DetectCanonicalKey(style);
            if (!string.IsNullOrEmpty(canonical))
            {
                _actualIdToCanonical[id] = canonical;
                if (!_canonicalToActualId.ContainsKey(canonical))
                {
                    _canonicalToActualId[canonical] = id;
                }
            }
        }
    }

    public IReadOnlyDictionary<string, Style> StylesById => _stylesById;

    public string GetCanonicalStyleKey(string? styleId)
    {
        if (string.IsNullOrEmpty(styleId))
            return DefaultParagraphStyleId != null && _actualIdToCanonical.TryGetValue(DefaultParagraphStyleId, out var defC)
                ? defC
                : "Normal";

        return _actualIdToCanonical.TryGetValue(styleId, out var c) ? c : styleId;
    }

    public string ResolveTargetStyleId(string requestedKey)
    {
        if (_stylesById.ContainsKey(requestedKey))
            return requestedKey;

        if (_canonicalToActualId.TryGetValue(requestedKey, out var actual))
            return actual;

        return requestedKey;
    }

    public EffectiveParagraphStyle ResolveStyleOnly(string? styleId)
    {
        var actualId = string.IsNullOrEmpty(styleId) ? (DefaultParagraphStyleId ?? "Normal") : styleId;
        var chain = BuildInheritanceChain(actualId);

        double fontSizePt = _defaultFontSizePt;
        bool isBold = false;
        string? fontName = _defaultFontName;
        string? eastAsiaFont = _defaultFontName;
        string? asciiFont = _defaultFontName;
        string? colorHex = null;
        int? spacingBefore = _defaultSpacingBeforeTwips;
        int? spacingAfter = _defaultSpacingAfterTwips;
        int? lineSpacingTwips = _defaultLineSpacingTwips;
        string lineRule = _defaultLineRule;
        int leftTwips = _defaultLeftTwips;
        int? leftChars = _defaultLeftChars;
        int rightTwips = _defaultRightTwips;
        int? rightChars = null;
        int firstLineTwips = _defaultFirstLineTwips;
        int? firstLineChars = _defaultFirstLineChars;
        int hangingTwips = _defaultHangingTwips;
        int? hangingChars = null;
        string justification = "Left";
        bool keepNext = false;
        int? outlineLevel = null;
        int? numId = null;
        int? ilvl = null;

        foreach (var style in chain)
        {
            if (style.StyleRunProperties is { } srp)
            {
                if (int.TryParse(srp.FontSize?.Val?.Value, out var hp) && hp > 0)
                    fontSizePt = hp / 2.0;
                if (srp.Bold is not null)
                    isBold = srp.Bold.Val?.Value ?? true;
                var ea = srp.RunFonts?.EastAsia?.Value;
                var asc = srp.RunFonts?.Ascii?.Value;
                if (!string.IsNullOrEmpty(ea)) eastAsiaFont = ea;
                if (!string.IsNullOrEmpty(asc)) asciiFont = asc;
                var fn = ea ?? asc;
                if (!string.IsNullOrEmpty(fn)) fontName = fn;
                if (!string.IsNullOrEmpty(srp.Color?.Val?.Value))
                    colorHex = srp.Color.Val.Value;
            }

            if (style.StyleParagraphProperties is { } spp)
            {
                if (spp.SpacingBetweenLines is { } sp)
                {
                    if (int.TryParse(sp.Before?.Value, out var sb)) spacingBefore = sb;
                    if (int.TryParse(sp.After?.Value, out var sa)) spacingAfter = sa;
                    if (int.TryParse(sp.Line?.Value, out var sl))
                    {
                        lineSpacingTwips = sl;
                        lineRule = sp.LineRule?.Value is { } lr ? ParseLineRule(lr) : "auto";
                    }
                    else if (sp.LineRule?.Value is { } lrOnly)
                    {
                        lineRule = ParseLineRule(lrOnly);
                    }
                }
                if (spp.Indentation is { } ind)
                {
                    ApplyIndentation(ind, fontSizePt, ref leftTwips, ref leftChars, ref rightTwips, ref rightChars,
                        ref firstLineTwips, ref firstLineChars, ref hangingTwips, ref hangingChars);
                }
                if (spp.Justification?.Val?.Value is { } jv)
                {
                    justification = OpenXmlHelpers.JustificationToString(jv);
                }
                if (spp.KeepNext is not null)
                {
                    keepNext = spp.KeepNext.Val?.Value ?? true;
                }
                if (spp.OutlineLevel?.Val?.Value is int ol)
                {
                    outlineLevel = ol;
                }
                if (spp.NumberingProperties is { } np)
                {
                    if (np.NumberingId?.Val?.Value is int nid) numId = nid;
                    if (np.NumberingLevelReference?.Val?.Value is int lvl) ilvl = lvl;
                }
            }
        }

        var canonical = GetCanonicalStyleKey(actualId);
        int? headingLevel = ParseHeadingLevel(canonical, outlineLevel);

        return new EffectiveParagraphStyle
        {
            StyleId = actualId,
            CanonicalStyleKey = canonical,
            HeadingLevel = headingLevel,
            OutlineLevel = outlineLevel,
            LeftTwips = leftTwips,
            LeftChars = leftChars,
            RightTwips = rightTwips,
            RightChars = rightChars,
            FirstLineTwips = firstLineTwips,
            FirstLineChars = firstLineChars,
            HangingTwips = hangingTwips,
            HangingChars = hangingChars,
            StyleLeftTwips = leftTwips,
            StyleLeftChars = leftChars,
            StyleRightTwips = rightTwips,
            StyleFirstLineTwips = firstLineTwips,
            StyleFirstLineChars = firstLineChars,
            StyleHangingTwips = hangingTwips,
            SpacingBeforeTwips = spacingBefore,
            SpacingAfterTwips = spacingAfter,
            StyleSpacingBeforeTwips = spacingBefore,
            StyleSpacingAfterTwips = spacingAfter,
            LineSpacingTwips = lineSpacingTwips,
            LineRule = lineRule,
            StyleLineSpacingTwips = lineSpacingTwips,
            StyleLineRule = lineRule,
            Justification = justification,
            KeepNext = keepNext,
            StyleKeepNext = keepNext,
            FontSizePt = fontSizePt,
            StyleFontSizePt = fontSizePt,
            IsBold = isBold,
            StyleIsBold = isBold,
            FontName = fontName,
            StyleFontName = fontName,
            StyleEastAsiaFontName = eastAsiaFont,
            StyleAsciiFontName = asciiFont,
            StyleColorHex = colorHex,
            NumId = numId,
            Ilvl = ilvl
        };
    }

    public EffectiveParagraphStyle ResolveParagraph(Paragraph p)
    {
        var pPr = p.ParagraphProperties;
        var styleId = pPr?.ParagraphStyleId?.Val?.Value ?? DefaultParagraphStyleId ?? "Normal";
        var eff = ResolveStyleOnly(styleId);

        int? numId = eff.NumId;
        int? ilvl = eff.Ilvl;
        if (pPr?.NumberingProperties is { } pNp)
        {
            if (pNp.NumberingId?.Val?.Value is int nid) numId = nid;
            if (pNp.NumberingLevelReference?.Val?.Value is int lvl) ilvl = lvl;
        }

        if (numId is int activeNumId && activeNumId > 0)
        {
            int activeIlvl = ilvl ?? 0;
            var lvlInfo = _numbering.ResolveLevel(activeNumId, activeIlvl);
            if (lvlInfo is not null)
            {
                eff.IsBulletList = lvlInfo.IsBullet;
                eff.IsNumberedList = !lvlInfo.IsBullet;
                eff.NumberingTabStopTwips = lvlInfo.TabStopTwips;
                if (lvlInfo.LeftTwips.HasValue) eff.LeftTwips = lvlInfo.LeftTwips.Value;
                if (lvlInfo.HangingTwips.HasValue)
                {
                    eff.HangingTwips = lvlInfo.HangingTwips.Value;
                    eff.FirstLineTwips = 0;
                    eff.FirstLineChars = null;
                }
                else if (lvlInfo.FirstLineTwips.HasValue)
                {
                    eff.FirstLineTwips = lvlInfo.FirstLineTwips.Value;
                    eff.HangingTwips = 0;
                    eff.HangingChars = null;
                }
            }
        }

        eff.NumId = numId;
        eff.Ilvl = ilvl;

        // Direct paragraph overrides
        if (pPr is not null)
        {
            if (pPr.Indentation is { } ind)
            {
                eff.HasDirectIndentOverride = true;
                int lt = eff.LeftTwips, rt = eff.RightTwips, ft = eff.FirstLineTwips, ht = eff.HangingTwips;
                int? lc = eff.LeftChars, rc = eff.RightChars, fc = eff.FirstLineChars, hc = eff.HangingChars;
                ApplyIndentation(ind, eff.FontSizePt, ref lt, ref lc, ref rt, ref rc, ref ft, ref fc, ref ht, ref hc);
                eff.LeftTwips = lt; eff.LeftChars = lc;
                eff.RightTwips = rt; eff.RightChars = rc;
                eff.FirstLineTwips = ft; eff.FirstLineChars = fc;
                eff.HangingTwips = ht; eff.HangingChars = hc;
            }

            if (pPr.SpacingBetweenLines is { } sp)
            {
                if (int.TryParse(sp.Before?.Value, out var sb))
                {
                    eff.SpacingBeforeTwips = sb;
                    eff.HasDirectSpacingOverride = true;
                }
                if (int.TryParse(sp.After?.Value, out var sa))
                {
                    eff.SpacingAfterTwips = sa;
                    eff.HasDirectSpacingOverride = true;
                }
                if (int.TryParse(sp.Line?.Value, out var sl))
                {
                    eff.LineSpacingTwips = sl;
                    eff.LineRule = sp.LineRule?.Value is { } lr ? ParseLineRule(lr) : "auto";
                    eff.HasDirectSpacingOverride = true;
                }
                else if (sp.LineRule?.Value is { } lrOnly)
                {
                    eff.LineRule = ParseLineRule(lrOnly);
                    eff.HasDirectSpacingOverride = true;
                }
            }

            if (pPr.Justification?.Val?.Value is { } jv)
            {
                eff.Justification = OpenXmlHelpers.JustificationToString(jv);
                eff.HasDirectJustificationOverride = true;
            }

            if (pPr.KeepNext is not null)
            {
                eff.KeepNext = pPr.KeepNext.Val?.Value ?? true;
                eff.HasDirectKeepNextOverride = true;
            }

            if (pPr.OutlineLevel?.Val?.Value is int ol)
            {
                eff.OutlineLevel = ol;
                eff.HeadingLevel ??= ol + 1;
            }
        }

        // Inspect runs for uniform direct font/size/bold overrides
        var runs = p.Elements<Run>().Where(r => r.Elements<Text>().Any(t => !string.IsNullOrEmpty(t.Text))).ToList();
        if (runs.Count > 0)
        {
            bool anyDirectFont = false;
            double? commonSize = null;
            bool allSameSize = true;
            bool allBold = true;

            foreach (var r in runs)
            {
                var rPr = r.RunProperties;
                if (rPr is not null)
                {
                    if (rPr.FontSize is not null || rPr.RunFonts is not null || rPr.Bold is not null || rPr.Color is not null)
                    {
                        anyDirectFont = true;
                    }
                }

                double rSize = eff.StyleFontSizePt;
                if (int.TryParse(rPr?.FontSize?.Val?.Value, out var hp) && hp > 0)
                    rSize = hp / 2.0;

                if (commonSize is null) commonSize = rSize;
                else if (Math.Abs(commonSize.Value - rSize) > 0.1) allSameSize = false;

                bool rBold = rPr?.Bold is not null ? (rPr.Bold.Val?.Value ?? true) : eff.StyleIsBold;
                if (!rBold) allBold = false;
            }

            if (allSameSize && commonSize.HasValue) eff.FontSizePt = commonSize.Value;
            eff.IsBold = allBold;
            eff.HasDirectFontOverride = anyDirectFont;
        }

        return eff;
    }

    private List<Style> BuildInheritanceChain(string styleId)
    {
        var chain = new List<Style>();
        var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var currentId = styleId;
        int depth = 0;

        while (!string.IsNullOrEmpty(currentId) && depth++ < 20 && visited.Add(currentId))
        {
            if (_stylesById.TryGetValue(currentId, out var style))
            {
                chain.Add(style);
                currentId = style.BasedOn?.Val?.Value ?? "";
            }
            else
            {
                break;
            }
        }

        chain.Reverse(); // Base -> Derived
        return chain;
    }

    private static string? DetectCanonicalKey(Style style)
    {
        var id = style.StyleId?.Value ?? "";
        var name = style.StyleName?.Val?.Value ?? "";
        var aliases = style.Aliases?.Val?.Value ?? "";
        var combined = $"{id}|{name}|{aliases}".ToLowerInvariant();

        if (id.Equals("Normal", StringComparison.OrdinalIgnoreCase) ||
            name.Equals("Normal", StringComparison.OrdinalIgnoreCase) ||
            id.Equals("標準", StringComparison.OrdinalIgnoreCase))
        {
            return "Normal";
        }

        for (int lvl = 1; lvl <= 9; lvl++)
        {
            if (id.Equals($"Heading{lvl}", StringComparison.OrdinalIgnoreCase) ||
                name.Equals($"heading {lvl}", StringComparison.OrdinalIgnoreCase) ||
                id.Equals($"見出し{lvl}", StringComparison.OrdinalIgnoreCase) ||
                combined.Contains($"見出し {lvl}") ||
                combined.Contains($"見出し{lvl}"))
            {
                return $"Heading{lvl}";
            }
        }

        if (id.Equals("Caption", StringComparison.OrdinalIgnoreCase) ||
            name.Equals("caption", StringComparison.OrdinalIgnoreCase) ||
            id.Equals("図表番号", StringComparison.OrdinalIgnoreCase) ||
            combined.Contains("図表番号"))
        {
            return "Caption";
        }

        if (id.Equals("ListParagraph", StringComparison.OrdinalIgnoreCase) ||
            name.Equals("List Paragraph", StringComparison.OrdinalIgnoreCase) ||
            combined.Contains("リスト段落"))
        {
            return "ListParagraph";
        }

        return null;
    }

    private static int? ParseHeadingLevel(string canonicalKey, int? outlineLevel)
    {
        if (canonicalKey.StartsWith("Heading", StringComparison.OrdinalIgnoreCase) &&
            int.TryParse(canonicalKey.AsSpan("Heading".Length), out var lvl) &&
            lvl is >= 1 and <= 9)
        {
            return lvl;
        }
        if (outlineLevel is >= 0 and <= 8)
        {
            return outlineLevel.Value + 1;
        }
        return null;
    }

    private static void ParseIndentation(
        Indentation ind,
        double fontSizePt,
        out int leftTwips,
        out int? leftChars,
        out int rightTwips,
        out int? rightChars,
        out int firstLineTwips,
        out int? firstLineChars,
        out int hangingTwips,
        out int? hangingChars)
    {
        leftTwips = 0; leftChars = null;
        rightTwips = 0; rightChars = null;
        firstLineTwips = 0; firstLineChars = null;
        hangingTwips = 0; hangingChars = null;

        ApplyIndentation(ind, fontSizePt, ref leftTwips, ref leftChars, ref rightTwips, ref rightChars,
            ref firstLineTwips, ref firstLineChars, ref hangingTwips, ref hangingChars);
    }

    private static void ApplyIndentation(
        Indentation ind,
        double fontSizePt,
        ref int leftTwips,
        ref int? leftChars,
        ref int rightTwips,
        ref int? rightChars,
        ref int firstLineTwips,
        ref int? firstLineChars,
        ref int hangingTwips,
        ref int? hangingChars)
    {
        if (ind.LeftChars?.Value is int lc)
        {
            leftChars = lc;
            leftTwips = OpenXmlHelpers.CharsToTwips(lc, fontSizePt);
        }
        else if (int.TryParse(ind.Left?.Value, out var lt))
        {
            leftTwips = lt;
            leftChars = null;
        }

        if (ind.RightChars?.Value is int rc)
        {
            rightChars = rc;
            rightTwips = OpenXmlHelpers.CharsToTwips(rc, fontSizePt);
        }
        else if (int.TryParse(ind.Right?.Value, out var rt))
        {
            rightTwips = rt;
            rightChars = null;
        }

        if (ind.HangingChars?.Value is int hc)
        {
            hangingChars = hc;
            hangingTwips = OpenXmlHelpers.CharsToTwips(hc, fontSizePt);
            firstLineTwips = 0;
            firstLineChars = null;
        }
        else if (int.TryParse(ind.Hanging?.Value, out var ht))
        {
            hangingTwips = ht;
            hangingChars = null;
            firstLineTwips = 0;
            firstLineChars = null;
        }
        else if (ind.FirstLineChars?.Value is int fc)
        {
            firstLineChars = fc;
            firstLineTwips = OpenXmlHelpers.CharsToTwips(fc, fontSizePt);
            hangingTwips = 0;
            hangingChars = null;
        }
        else if (int.TryParse(ind.FirstLine?.Value, out var ft))
        {
            firstLineTwips = ft;
            firstLineChars = null;
            hangingTwips = 0;
            hangingChars = null;
        }
    }

    private static string ParseLineRule(LineSpacingRuleValues lr)
    {
        if (lr == LineSpacingRuleValues.Exact) return "exact";
        if (lr == LineSpacingRuleValues.AtLeast) return "atLeast";
        return "auto";
    }
}
