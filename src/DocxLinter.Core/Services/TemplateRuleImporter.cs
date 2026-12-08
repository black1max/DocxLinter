using DocumentFormat.OpenXml.Packaging;
using DocxLinter.Core.Engine;
using DocxLinter.Core.Models;

namespace DocxLinter.Core.Services;

public static class TemplateRuleImporter
{
    public static LinterProfile ImportFromTemplate(string templatePath)
    {
        if (!File.Exists(templatePath))
            throw new FileNotFoundException("基準テンプレートファイルが見つかりません。", templatePath);

        using var fs = new FileStream(templatePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var ms = new MemoryStream();
        fs.CopyTo(ms);
        ms.Position = 0;

        using var doc = WordprocessingDocument.Open(ms, false);
        var mainPart = doc.MainDocumentPart
            ?? throw new InvalidDataException("テンプレートに MainDocumentPart がありません。");

        var numbering = new NumberingResolver(mainPart);
        var styleResolver = new StyleHierarchyResolver(mainPart, numbering);

        var profile = LinterProfile.CreateDefault();
        profile.ProfileName = $"テンプレート取込 ({Path.GetFileName(templatePath)})";
        profile.TemplatePath = Path.GetFileName(templatePath);
        profile.Rules.StyleRules.Clear();

        string[] targetKeys =
        [
            "Normal",
            "Heading1", "Heading2", "Heading3", "Heading4", "Heading5", "Heading6",
            "Caption",
            "BodyLevel1", "BodyLevel2", "BodyLevel3", "BodyLevel4", "BodyLevel5", "BodyLevel6"
        ];
        foreach (var key in targetKeys)
        {
            var actualId = styleResolver.ResolveTargetStyleId(key);
            if (!styleResolver.StylesById.ContainsKey(actualId)) continue;

            var eff = styleResolver.ResolveStyleOnly(actualId);

            profile.TemplateStyles.Add(new TemplateStyleSnapshot
            {
                StyleId = actualId,
                CanonicalKey = key,
                LeftTwips = eff.StyleLeftTwips,
                LeftChars = eff.StyleLeftChars,
                FirstLineTwips = eff.StyleFirstLineTwips,
                FirstLineChars = eff.StyleFirstLineChars,
                HangingTwips = eff.StyleHangingTwips,
                RightTwips = eff.StyleRightTwips,
                SpacingBeforeTwips = eff.StyleSpacingBeforeTwips,
                SpacingAfterTwips = eff.StyleSpacingAfterTwips,
                KeepNext = eff.StyleKeepNext,
                Justification = eff.Justification,
                FontSizePt = eff.StyleFontSizePt,
                IsBold = eff.StyleIsBold,
                FontName = eff.StyleFontName,
                EastAsiaFontName = eff.StyleEastAsiaFontName,
                AsciiFontName = eff.StyleAsciiFontName,
                ColorHex = eff.StyleColorHex,
                OutlineLevel = eff.OutlineLevel,
                CreateIfMissing = true
            });

            if (key == "Caption")
            {
                profile.Rules.Figures.CaptionStyleId = actualId;
                profile.Rules.Figures.Alignment = eff.Justification;
                continue;
            }

            if (key.StartsWith("BodyLevel", StringComparison.Ordinal))
            {
                continue;
            }

            profile.Rules.StyleRules.Add(new StyleRuleEntry
            {
                TargetStyleId = key,
                AllowDirectIndentOverride = false,
                AllowDirectFontOverride = key == "Normal",
                AllowDirectSpacingOverride = false,
                RequireKeepNext = key.StartsWith("Heading", StringComparison.Ordinal) ? eff.StyleKeepNext : null,
                ExpectedIndent = new ExpectedIndentConfig
                {
                    LeftChars = eff.StyleLeftChars ?? 0,
                    FirstLineChars = eff.StyleFirstLineChars ?? 0,
                    RightChars = 0
                },
                ToleranceTwips = 20
            });
        }

        if (profile.Rules.StyleRules.Count == 0)
        {
            return LinterProfile.CreateDefault();
        }

        return profile;
    }
}
