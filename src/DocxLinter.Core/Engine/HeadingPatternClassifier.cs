using System.Text.RegularExpressions;

namespace DocxLinter.Core.Engine;

public static class HeadingPatternClassifier
{
    private static readonly Regex ChapterKanjiRegex = new(
        @"^第\s*[0-9一二三四五六七八九十百]+\s*章(?:$|[\s　:：・]+.+)",
        RegexOptions.Compiled);

    private static readonly Regex SectionKanjiRegex = new(
        @"^第\s*[0-9一二三四五六七八九十百]+\s*節(?:$|[\s　:：・]+.+)",
        RegexOptions.Compiled);

    private static readonly Regex SubsectionKanjiRegex = new(
        @"^第\s*[0-9一二三四五六七八九十百]+\s*項(?:$|[\s　:：・]+.+)",
        RegexOptions.Compiled);

    private static readonly Regex ItemKanjiRegex = new(
        @"^第\s*[0-9一二三四五六七八九十百]+\s*目(?:$|[\s　:：・]+.+)",
        RegexOptions.Compiled);

    private static readonly Regex Level4NumRegex = new(
        @"^[0-9]+\.[0-9]+\.[0-9]+\.[0-9]+\.?[\s　]+\S+",
        RegexOptions.Compiled);

    private static readonly Regex Level3NumRegex = new(
        @"^[0-9]+\.[0-9]+\.[0-9]+\.?[\s　]+\S+",
        RegexOptions.Compiled);

    private static readonly Regex Level2NumRegex = new(
        @"^[0-9]+\.[0-9]+\.?[\s　]+\S+",
        RegexOptions.Compiled);

    private static readonly Regex Level1NumRegex = new(
        @"^[0-9]+\.[\s　]+\S+",
        RegexOptions.Compiled);

    private static readonly Regex SubParenNumRegex = new(
        @"^\([0-9]+\)[\s　]+\S+",
        RegexOptions.Compiled);

    private static readonly Regex SubKanaAlphaRegex = new(
        @"^(?:[アイウエオカキクケコサシスセソタチツテト]|[a-zA-Z])[\.\)][\s　]+\S+",
        RegexOptions.Compiled);

    public static bool TryClassifyExplicitHeadingLevel(
        string rawText,
        bool includeSubItems,
        out int expectedLevel,
        out string patternLabel)
    {
        expectedLevel = 0;
        patternLabel = "";

        if (string.IsNullOrWhiteSpace(rawText)) return false;
        var trimmed = rawText.Trim();
        if (trimmed.Length is < 2 or > 70) return false;

        char last = trimmed[^1];
        if (last is '。' or '、' or '，') return false;

        if (trimmed.StartsWith("図", StringComparison.Ordinal) ||
            trimmed.StartsWith("表", StringComparison.Ordinal) ||
            trimmed.StartsWith("Fig", StringComparison.OrdinalIgnoreCase) ||
            trimmed.StartsWith("Table", StringComparison.OrdinalIgnoreCase))
        {
            return false;
        }

        var norm = NormalizeHeadingSymbols(trimmed);

        if (ChapterKanjiRegex.IsMatch(norm))
        {
            expectedLevel = 1;
            patternLabel = "章 (第N章)";
            return true;
        }
        if (SectionKanjiRegex.IsMatch(norm))
        {
            expectedLevel = 2;
            patternLabel = "節 (第N節)";
            return true;
        }
        if (SubsectionKanjiRegex.IsMatch(norm))
        {
            expectedLevel = 3;
            patternLabel = "項 (第N項)";
            return true;
        }
        if (ItemKanjiRegex.IsMatch(norm))
        {
            expectedLevel = 4;
            patternLabel = "目 (第N目)";
            return true;
        }
        if (Level4NumRegex.IsMatch(norm))
        {
            expectedLevel = 4;
            patternLabel = "目 (N.N.N.N)";
            return true;
        }
        if (Level3NumRegex.IsMatch(norm))
        {
            expectedLevel = 3;
            patternLabel = "項 (N.N.N)";
            return true;
        }
        if (Level2NumRegex.IsMatch(norm))
        {
            expectedLevel = 2;
            patternLabel = "節 (N.N)";
            return true;
        }
        if (Level1NumRegex.IsMatch(norm))
        {
            expectedLevel = 1;
            patternLabel = "章 (N.)";
            return true;
        }

        if (includeSubItems && norm.Length <= 45)
        {
            if (SubParenNumRegex.IsMatch(norm))
            {
                expectedLevel = 5;
                patternLabel = "細目 ((N))";
                return true;
            }
            if (SubKanaAlphaRegex.IsMatch(norm))
            {
                expectedLevel = 6;
                patternLabel = "細目 (記号)";
                return true;
            }
        }

        return false;
    }

    private static string NormalizeHeadingSymbols(string input)
    {
        var chars = input.ToCharArray();
        for (int i = 0; i < chars.Length; i++)
        {
            chars[i] = chars[i] switch
            {
                >= '０' and <= '９' => (char)('0' + (chars[i] - '０')),
                '（' => '(',
                '）' => ')',
                '．' => '.',
                _ => chars[i]
            };
        }
        return new string(chars);
    }
}
