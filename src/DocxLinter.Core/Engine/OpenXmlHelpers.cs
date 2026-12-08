using System.Globalization;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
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
    public double MaxImageWidthPt { get; init; }
    public double MaxImageHeightPt { get; init; }
    public bool IsInsideTable { get; init; }
    public bool IsInsideTextBox { get; init; }

    public bool IsProtectedFromAutoFix => HasMath || HasTocField || HasPageBreak;

    public bool IsQualifyingFigure(double minWidthPt, double minHeightPt) =>
        HasDrawing && MaxImageWidthPt >= minWidthPt && MaxImageHeightPt >= minHeightPt;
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
        // Fast traversal collecting Text & DeletedText? Only visible Text & TabChar
        var sb = new System.Text.StringBuilder();
        foreach (var child in p.Descendants())
        {
            switch (child)
            {
                case Text t:
                    sb.Append(t.Text);
                    break;
                case TabChar:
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
        double maxW = 0;
        double maxH = 0;

        foreach (var d in p.Descendants<Drawing>())
        {
            hasDrawing = true;
            foreach (var inline in d.Descendants<DrawingML.Inline>())
            {
                if (inline.Extent?.Cx?.HasValue == true)
                    maxW = Math.Max(maxW, EmuToPoints(inline.Extent.Cx.Value));
                if (inline.Extent?.Cy?.HasValue == true)
                    maxH = Math.Max(maxH, EmuToPoints(inline.Extent.Cy.Value));
            }
            foreach (var anchor in d.Descendants<DrawingML.Anchor>())
            {
                if (anchor.Extent?.Cx?.HasValue == true)
                    maxW = Math.Max(maxW, EmuToPoints(anchor.Extent.Cx.Value));
                if (anchor.Extent?.Cy?.HasValue == true)
                    maxH = Math.Max(maxH, EmuToPoints(anchor.Extent.Cy.Value));
            }
        }

        foreach (var pict in p.Descendants<Picture>())
        {
            hasDrawing = true;
            foreach (var shape in pict.Descendants<Vml.Shape>())
            {
                var style = shape.Style?.Value;
                if (!string.IsNullOrEmpty(style))
                {
                    var (w, h) = ParseVmlDimensionsPt(style);
                    maxW = Math.Max(maxW, w);
                    maxH = Math.Max(maxH, h);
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
            MaxImageWidthPt = maxW,
            MaxImageHeightPt = maxH,
            IsInsideTable = isInsideTable,
            IsInsideTextBox = isInsideTextBox
        };
    }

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
}
