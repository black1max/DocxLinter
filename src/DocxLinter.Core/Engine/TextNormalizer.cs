using System.Text;

namespace DocxLinter.Core.Engine;

public static class TextNormalizer
{
    private static readonly Dictionary<char, char> HalfWidthKanaMap = new()
    {
        ['｡'] = '。', ['｢'] = '「', ['｣'] = '」', ['､'] = '、', ['･'] = '・',
        ['ｦ'] = 'ヲ', ['ｧ'] = 'ァ', ['ｨ'] = 'ィ', ['ｩ'] = 'ゥ', ['ｪ'] = 'ェ',
        ['ｫ'] = 'ォ', ['ｬ'] = 'ャ', ['ｭ'] = 'ュ', ['ｮ'] = 'ョ', ['ｯ'] = 'ッ',
        ['ｰ'] = 'ー', ['ｱ'] = 'ア', ['ｲ'] = 'イ', ['ｳ'] = 'ウ', ['ｴ'] = 'エ',
        ['ｵ'] = 'オ', ['ｶ'] = 'カ', ['ｷ'] = 'キ', ['ｸ'] = 'ク', ['ｹ'] = 'ケ',
        ['ｺ'] = 'コ', ['ｻ'] = 'サ', ['ｼ'] = 'シ', ['ｽ'] = 'ス', ['ｾ'] = 'セ',
        ['ｿ'] = 'ソ', ['ﾀ'] = 'タ', ['ﾁ'] = 'チ', ['ﾂ'] = 'ツ', ['ﾃ'] = 'テ',
        ['ﾄ'] = 'ト', ['ﾅ'] = 'ナ', ['ﾆ'] = 'ニ', ['ﾇ'] = 'ヌ', ['ﾈ'] = 'ネ',
        ['ﾉ'] = 'ノ', ['ﾊ'] = 'ハ', ['ﾋ'] = 'ヒ', ['ﾌ'] = 'フ', ['ﾍ'] = 'ヘ',
        ['ﾎ'] = 'ホ', ['ﾏ'] = 'マ', ['ﾐ'] = 'ミ', ['ﾑ'] = 'ム', ['ﾒ'] = 'メ',
        ['ﾓ'] = 'モ', ['ﾔ'] = 'ヤ', ['ﾕ'] = 'ユ', ['ﾖ'] = 'ヨ', ['ﾗ'] = 'ラ',
        ['ﾘ'] = 'リ', ['ﾙ'] = 'ル', ['ﾚ'] = 'レ', ['ﾛ'] = 'ロ', ['ﾜ'] = 'ワ',
        ['ﾝ'] = 'ン', ['ﾞ'] = '゛', ['ﾟ'] = '゜'
    };

    private static readonly Dictionary<char, char> DakutenMap = new()
    {
        ['ｶ'] = 'ガ', ['ｷ'] = 'ギ', ['ｸ'] = 'グ', ['ｹ'] = 'ゲ', ['ｺ'] = 'ゴ',
        ['ｻ'] = 'ザ', ['ｼ'] = 'ジ', ['ｽ'] = 'ズ', ['ｾ'] = 'ゼ', ['ｿ'] = 'ゾ',
        ['ﾀ'] = 'ダ', ['ﾁ'] = 'ヂ', ['ﾂ'] = 'ヅ', ['ﾃ'] = 'デ', ['ﾄ'] = 'ド',
        ['ﾊ'] = 'バ', ['ﾋ'] = 'ビ', ['ﾌ'] = 'ブ', ['ﾍ'] = 'ベ', ['ﾎ'] = 'ボ',
        ['ｳ'] = 'ヴ', ['ﾜ'] = 'ヷ', ['ｦ'] = 'ヺ'
    };

    private static readonly Dictionary<char, char> HandakutenMap = new()
    {
        ['ﾊ'] = 'パ', ['ﾋ'] = 'ピ', ['ﾌ'] = 'プ', ['ﾍ'] = 'ペ', ['ﾎ'] = 'ポ'
    };

    private static bool IsDigitChar(char c) => (c is >= '0' and <= '9') || (c is >= '０' and <= '９');

    public static string NormalizePunctuation(string text, string targetComma, string targetPeriod)
    {
        if (string.IsNullOrEmpty(text)) return text;

        char commaChar = string.IsNullOrEmpty(targetComma) ? '、' : targetComma[0];
        char periodChar = string.IsNullOrEmpty(targetPeriod) ? '。' : targetPeriod[0];

        StringBuilder? sb = null;
        for (int i = 0; i < text.Length; i++)
        {
            char c = text[i];
            char? replacement = null;

            if ((c == '，' || c == '、') && c != commaChar)
            {
                bool betweenDigits = i > 0 && i + 1 < text.Length && IsDigitChar(text[i - 1]) && IsDigitChar(text[i + 1]);
                if (!betweenDigits) replacement = commaChar;
            }
            else if ((c == '．' || c == '。') && c != periodChar)
            {
                bool betweenDigits = i > 0 && i + 1 < text.Length && IsDigitChar(text[i - 1]) && IsDigitChar(text[i + 1]);
                if (!betweenDigits) replacement = periodChar;
            }

            if (replacement.HasValue)
            {
                sb ??= new StringBuilder(text, 0, i, text.Length);
                sb.Append(replacement.Value);
            }
            else if (sb is not null)
            {
                sb.Append(c);
            }
        }

        return sb?.ToString() ?? text;
    }

    public static string NormalizeWidth(string text, bool fullWidthAlnumToHalf, bool halfWidthKatakanaToFull)
    {
        if (string.IsNullOrEmpty(text)) return text;

        StringBuilder? sb = null;
        for (int i = 0; i < text.Length; i++)
        {
            char c = text[i];

            if (fullWidthAlnumToHalf)
            {
                char? half = c switch
                {
                    >= '０' and <= '９' => (char)('0' + (c - '０')),
                    >= 'Ａ' and <= 'Ｚ' => (char)('A' + (c - 'Ａ')),
                    >= 'ａ' and <= 'ｚ' => (char)('a' + (c - 'ａ')),
                    _ => null
                };
                if (half.HasValue)
                {
                    sb ??= new StringBuilder(text, 0, i, text.Length);
                    sb.Append(half.Value);
                    continue;
                }
                if (c == '．' && i > 0 && i + 1 < text.Length && IsDigitChar(text[i - 1]) && IsDigitChar(text[i + 1]))
                {
                    sb ??= new StringBuilder(text, 0, i, text.Length);
                    sb.Append('.');
                    continue;
                }
            }

            if (halfWidthKatakanaToFull && c is >= '\uFF61' and <= '\uFF9F')
            {
                if (i + 1 < text.Length)
                {
                    char next = text[i + 1];
                    if (next == 'ﾞ' && DakutenMap.TryGetValue(c, out var dChar))
                    {
                        sb ??= new StringBuilder(text, 0, i, text.Length);
                        sb.Append(dChar);
                        i++;
                        continue;
                    }
                    if (next == 'ﾟ' && HandakutenMap.TryGetValue(c, out var hChar))
                    {
                        sb ??= new StringBuilder(text, 0, i, text.Length);
                        sb.Append(hChar);
                        i++;
                        continue;
                    }
                }

                if (HalfWidthKanaMap.TryGetValue(c, out var full))
                {
                    sb ??= new StringBuilder(text, 0, i, text.Length);
                    sb.Append(full);
                    continue;
                }
            }

            if (sb is not null)
            {
                sb.Append(c);
            }
        }

        return sb?.ToString() ?? text;
    }

    public static bool HasTrailingSpaces(string text)
    {
        if (string.IsNullOrEmpty(text)) return false;
        char last = text[^1];
        return last == ' ' || last == '　';
    }
}
