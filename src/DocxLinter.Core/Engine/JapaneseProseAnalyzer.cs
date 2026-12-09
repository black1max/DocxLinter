using System.Buffers;
using System.Text;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxLinter.Core.Models;

namespace DocxLinter.Core.Engine;

public sealed class ProseDocumentContext
{
    public string? TargetWritingStyle { get; init; } // "DesuMasu" | "DaDearu" | null
    public int DesuMasuCount { get; init; }
    public int DaDearuCount { get; init; }
    public Dictionary<string, string> VariantReplacements { get; } = new(StringComparer.Ordinal);
}

public static class JapaneseProseAnalyzer
{
    private readonly record struct GuardedRule(string Source, string Target, string ForbiddenPrevChars, string ForbiddenNextChars);

    private static readonly SearchValues<char> SentenceEndChars = SearchValues.Create("。！？!?");
    private static readonly SearchValues<char> BracketChars = SearchValues.Create("「」『』（）()【】［］");
    private static readonly SearchValues<char> CommaChars = SearchValues.Create("、，");

    // PRS-01 endings
    private static readonly string[] DesuMasuEndings =
    [
        "ではありませんでした", "ではありません", "ませんでした", "でしょうか",
        "でしょう", "ください", "ました", "でした", "ません", "です", "ます"
    ];

    private static readonly string[] DaDearuEndings =
    [
        "ではなかった", "ではない", "であった", "である", "だった",
        "ものだ", "ことだ", "のだ",
        "できない", "できる", "しない", "した", "する",
        "ある", "いる", "なる", "示す", "行う"
    ];

    private static readonly (string From, string To)[] ToDesuMasuMap =
    [
        ("ではなかった", "ではありませんでした"),
        ("ではない", "ではありません"),
        ("であった", "でした"),
        ("だった", "でした"),
        ("である", "です"),
        ("ものだ", "ものです"),
        ("ことだ", "ことです"),
        ("のだ", "のです"),
        ("できない", "できません"),
        ("できる", "できます"),
        ("しない", "しません"),
        ("した", "しました"),
        ("する", "します"),
        ("ある", "あります"),
        ("いる", "います"),
        ("なる", "なります"),
        ("示す", "示します"),
        ("行う", "行います")
    ];

    private static readonly (string From, string To)[] ToDaDearuMap =
    [
        ("ではありませんでした", "ではなかった"),
        ("ではありません", "ではない"),
        ("でした", "であった"),
        ("のです", "のだ"),
        ("ものです", "ものだ"),
        ("ことです", "ことだ"),
        ("です", "である"),
        ("できません", "できない"),
        ("できます", "できる"),
        ("しません", "しない"),
        ("しました", "した"),
        ("します", "する"),
        ("あります", "ある"),
        ("います", "いる"),
        ("なります", "なる"),
        ("示します", "示す"),
        ("行います", "行う")
    ];

    // PRS-02: Auxiliary kanji -> hiragana (context-safe)
    private static readonly GuardedRule[] AuxiliaryKanjiRules =
    [
        new("出来る", "できる", "", ""),
        new("出来ま", "できま", "", ""),
        new("出来な", "できな", "", ""),
        new("出来ず", "できず", "", ""),
        new("出来た", "できた", "", ""),
        new("出来て", "できて", "", ""),
        new("出来れ", "できれ", "", ""),
        new("下さい", "ください", "", ""),
        new("致します", "いたします", "一合招誘拉", ""),
        new("致しまし", "いたしまし", "一合招誘拉", ""),
        new("致しませ", "いたしませ", "一合招誘拉", ""),
        new("致して", "いたして", "一合招誘拉", ""),
        new("する事", "すること", "", ""),
        new("した事", "したこと", "", ""),
        new("ない事", "ないこと", "", ""),
        new("ある事", "あること", "", ""),
        new("いる事", "いること", "", ""),
        new("なる事", "なること", "", ""),
        new("できる事", "できること", "", ""),
        new("する時", "するとき", "", ""),
        new("した時", "したとき", "", ""),
        new("ない時", "ないとき", "", ""),
        new("ある時", "あるとき", "", ""),
        new("いる時", "いるとき", "", ""),
        new("する為", "するため", "", ""),
        new("した為", "したため", "", ""),
        new("ない為", "ないため", "", ""),
        new("その為", "そのため", "", ""),
        new("この為", "このため", "", ""),
        new("する様", "するよう", "", ""),
        new("した様", "したよう", "", ""),
        new("その様", "そのよう", "", ""),
        new("この様", "このよう", "", ""),
        new("どの様", "どのよう", "", ""),
        new("及び", "および", "", ""),
        new("又は", "または", "", ""),
        new("但し", "ただし", "", ""),
        new("更に", "さらに", "", ""),
        new("殆ど", "ほとんど", "", ""),
        new("予め", "あらかじめ", "", ""),
        new("何れ", "いずれ", "", ""),
        new("所謂", "いわゆる", "", ""),
        new("是非", "ぜひ", "", "")
    ];

    // PRS-02: Katakana prolonged sound stems
    private static readonly (string ShortForm, string ForbiddenNextWhenAddingBar)[] KatakanaStems =
    [
        ("サーバ", "ーン"),
        ("ユーザ", "ービ"),
        ("フォルダ", "ー"),
        ("プリンタ", "ーブ"),
        ("ブラウザ", "ー"),
        ("パラメータ", "ー"),
        ("コンピュータ", "ー"),
        ("モニタ", "ーリ"),
        ("エディタ", "ー"),
        ("アダプタ", "ー"),
        ("コネクタ", "ー"),
        ("コンストラクタ", "ー"),
        ("プロバイダ", "ー"),
        ("ベンダ", "ー"),
        ("ヘッダ", "ー"),
        ("フッタ", "ー"),
        ("メモリ", "ーア"),
        ("カテゴリ", "ー"),
        ("セキュリティ", "ー"),
        ("ディレクトリ", "ー"),
        ("プロパティ", "ー")
    ];

    // PRS-02: Intra-document variant groups
    private static readonly string[][] VariantGroups =
    [
        ["インターフェース", "インタフェース", "インターフェイス", "インタフェイス"],
        ["行う", "行なう"],
        ["問い合わせ", "問合せ", "問合わせ"],
        ["打ち合わせ", "打合せ"],
        ["組み合わせ", "組合せ"],
        ["申し込み", "申込み"],
        ["取り扱い", "取扱い"],
        ["見積もり", "見積り"],
        ["引っ越し", "引越し"]
    ];

    // PRS-04: Ra-nuki / I-nuki
    private static readonly (string Wrong, string Correct)[] RaNukiINukiRules =
    [
        ("見れない", "見られない"), ("見れます", "見られます"), ("見れた", "見られた"), ("見れる", "見られる"),
        ("出れない", "出られない"), ("出れます", "出られます"), ("出れた", "出られた"), ("出れる", "出られる"),
        ("食べれない", "食べられない"), ("食べれます", "食べられます"), ("食べれた", "食べられた"), ("食べれる", "食べられる"),
        ("来れない", "来られない"), ("来れます", "来られます"), ("来れた", "来られた"), ("来れる", "来られる"),
        ("考えれない", "考えられない"), ("考えれます", "考えられます"), ("考えれた", "考えられた"), ("考えれる", "考えられる"),
        ("調べれない", "調べられない"), ("調べれます", "調べられます"), ("調べれた", "調べられた"), ("調べれる", "調べられる"),
        ("受けれない", "受けられない"), ("受けれます", "受けられます"), ("受けれた", "受けられた"), ("受けれる", "受けられる"),
        ("止めれる", "止められる"), ("変えれる", "変えられる"), ("決めれる", "決められる"),
        ("書いてる", "書いている"), ("見てる", "見ている"), ("出てる", "出ている"),
        ("なってる", "なっている"), ("知ってる", "知っている"), ("持ってる", "持っている"),
        ("使ってる", "使っている"), ("行ってる", "行っている"), ("言ってる", "言っている"), ("やってる", "やっている")
    ];

    // PRS-04: Tautology (重言)
    private static readonly (string Wrong, string Correct)[] TautologyRules =
    [
        ("まず最初に", "まず"),
        ("一番最初", "最初"),
        ("一番最後", "最後"),
        ("各項目ごと", "各項目"),
        ("各ファイルごと", "各ファイル"),
        ("各ユーザーごと", "各ユーザー"),
        ("各ユーザごと", "各ユーザ"),
        ("過半数を超える", "過半数に達する"),
        ("違和感を感じる", "違和感を覚える"),
        ("後で後悔する", "後悔する"),
        ("あらかじめ予約", "予約"),
        ("まだ未定", "未定"),
        ("まだ未実装", "未実装"),
        ("まだ未対応", "未対応"),
        ("必ず必須", "必須")
    ];

    // PRS-04: Redundant expressions (冗長表現)
    private static readonly (string Wrong, string Correct)[] RedundantRules =
    [
        ("することが可能である", "できる"),
        ("することが可能です", "できます"),
        ("することが可能な", "可能な"),
        ("ということができる", "といえる"),
        ("ということができます", "といえます"),
        ("であると言える", "といえる"),
        ("であると言えます", "といえます")
    ];

    // PRS-06: Fixed platform-dependent char map
    private static readonly Dictionary<char, string> PlatformCharMap = new()
    {
        ['㈱'] = "株式会社",
        ['㍿'] = "株式会社",
        ['㈲'] = "有限会社",
        ['㈹'] = "代表",
        ['№'] = "No.",
        ['℡'] = "TEL",
        ['㋿'] = "令和",
        ['㍻'] = "平成",
        ['㍼'] = "昭和",
        ['㍽'] = "大正",
        ['㍾'] = "明治",
        ['㎜'] = "mm",
        ['㎝'] = "cm",
        ['㎞'] = "km",
        ['㎎'] = "mg",
        ['㎏'] = "kg",
        ['㏄'] = "cc",
        ['㎡'] = "m2",
        ['㍉'] = "ミリ",
        ['㌔'] = "キロ",
        ['㌢'] = "センチ",
        ['㍍'] = "メートル",
        ['㌘'] = "グラム",
        ['㌧'] = "トン",
        ['㍑'] = "リットル",
        ['㍗'] = "ワット",
        ['㌍'] = "カロリー",
        ['㌦'] = "ドル",
        ['㌫'] = "%",
        ['㌻'] = "ページ"
    };

    private static readonly string[] RomanUpper = ["I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X", "XI", "XII"];
    private static readonly string[] RomanLower = ["i", "ii", "iii", "iv", "v", "vi", "vii", "viii", "ix", "x", "xi", "xii"];

    public static ProseDocumentContext AnalyzeDocumentContext(
        IReadOnlyList<Paragraph> paragraphs,
        IReadOnlyList<EffectiveParagraphStyle> styles,
        IReadOnlyList<ParagraphProtectionInfo> protections,
        IReadOnlyList<string?> outsideTexts,
        LinterProfile profile)
    {
        var cfg = profile.Rules.Prose;
        int desuMasu = 0;
        int daDearu = 0;

        int[][]? variantCounts = cfg.UnifyOrthographyAndTerms && cfg.DetectIntraDocumentVariants
            ? VariantGroups.Select(g => new int[g.Length]).ToArray()
            : null;

        for (int i = 0; i < paragraphs.Count; i++)
        {
            var prot = protections[i];
            if (prot.IsInsideTable && profile.Options.IgnoreTables) continue;
            if (prot.IsInsideTextBox && profile.Options.IgnoreTextBoxes) continue;
            if (prot.IsProtectedFromAutoFix || prot.HasDrawing) continue;

            var text = outsideTexts[i];
            if (string.IsNullOrWhiteSpace(text)) continue;

            var st = styles[i];
            if (cfg.CheckWritingStyleMix &&
                !st.HeadingLevel.HasValue &&
                !st.CanonicalStyleKey.Equals("Caption", StringComparison.OrdinalIgnoreCase))
            {
                CountWritingStylesInParagraph(text, ref desuMasu, ref daDearu);
            }

            if (variantCounts is not null)
            {
                for (int g = 0; g < VariantGroups.Length; g++)
                {
                    var group = VariantGroups[g];
                    for (int k = 0; k < group.Length; k++)
                    {
                        var term = group[k];
                        if (text.Contains(term, StringComparison.Ordinal))
                        {
                            variantCounts[g][k] += CountOccurrences(text, term);
                        }
                    }
                }
            }
        }

        string? targetStyle = null;
        if (cfg.CheckWritingStyleMix)
        {
            if (string.Equals(cfg.PreferredWritingStyle, "DesuMasu", StringComparison.OrdinalIgnoreCase))
                targetStyle = "DesuMasu";
            else if (string.Equals(cfg.PreferredWritingStyle, "DaDearu", StringComparison.OrdinalIgnoreCase))
                targetStyle = "DaDearu";
            else if (desuMasu > 0 && daDearu > 0)
                targetStyle = desuMasu >= daDearu ? "DesuMasu" : "DaDearu";
        }

        var ctx = new ProseDocumentContext
        {
            TargetWritingStyle = targetStyle,
            DesuMasuCount = desuMasu,
            DaDearuCount = daDearu
        };

        if (variantCounts is not null)
        {
            for (int g = 0; g < VariantGroups.Length; g++)
            {
                var counts = variantCounts[g];
                int activeVariants = 0;
                int bestIdx = 0;
                int bestCount = -1;
                for (int k = 0; k < counts.Length; k++)
                {
                    if (counts[k] > 0) activeVariants++;
                    if (counts[k] > bestCount)
                    {
                        bestCount = counts[k];
                        bestIdx = k;
                    }
                }

                if (activeVariants >= 2 && bestCount > 0)
                {
                    string preferred = VariantGroups[g][bestIdx];
                    for (int k = 0; k < counts.Length; k++)
                    {
                        if (k != bestIdx && counts[k] > 0)
                        {
                            ctx.VariantReplacements[VariantGroups[g][k]] = preferred;
                        }
                    }
                }
            }
        }

        return ctx;
    }

    public static void EvaluateParagraph(
        string plainOutside,
        EffectiveParagraphStyle st,
        int paragraphNumber,
        string partLocation,
        string excerpt,
        string filePath,
        ProseProofreadingConfig cfg,
        ProseDocumentContext ctx,
        List<DiagnosticItem> diagnostics)
    {
        if (string.IsNullOrWhiteSpace(plainOutside)) return;

        bool isBodyProse = !st.HeadingLevel.HasValue &&
                           !st.CanonicalStyleKey.Equals("Caption", StringComparison.OrdinalIgnoreCase);

        // PRS-01: Writing style mix
        if (cfg.CheckWritingStyleMix && isBodyProse && ctx.TargetWritingStyle is not null)
        {
            EvaluateWritingStyle(plainOutside, paragraphNumber, partLocation, excerpt, filePath, cfg, ctx.TargetWritingStyle, diagnostics);
        }

        // PRS-02: Orthography, auxiliary kanji, katakana bar, intra-doc variants, custom dictionary
        if (cfg.UnifyOrthographyAndTerms)
        {
            EvaluateOrthographyAndTerms(plainOutside, paragraphNumber, partLocation, excerpt, filePath, cfg, ctx, diagnostics);
        }

        // PRS-03: Bracket / quote pairing
        if (cfg.CheckBracketPairing && plainOutside.AsSpan().IndexOfAny(BracketChars) >= 0)
        {
            EvaluateBracketPairing(plainOutside, paragraphNumber, partLocation, excerpt, filePath, diagnostics);
        }

        // PRS-04: Ra-nuki / I-nuki / Tautology / Redundancy
        if (cfg.CheckGrammarAndRedundancy)
        {
            EvaluateGrammarAndRedundancy(plainOutside, paragraphNumber, partLocation, excerpt, filePath, cfg, diagnostics);
        }

        // PRS-05: Readability (long sentence, excess commas, consecutive "の", consecutive Kanji)
        if (cfg.CheckReadability && isBodyProse)
        {
            EvaluateReadability(plainOutside, paragraphNumber, partLocation, excerpt, filePath, cfg, diagnostics);
        }

        // PRS-06: Platform-dependent characters & circled numbers
        if (cfg.CheckPlatformDependentChars && ContainsPotentialPlatformChar(plainOutside))
        {
            EvaluatePlatformChars(plainOutside, paragraphNumber, partLocation, excerpt, filePath, cfg, diagnostics);
        }
    }

    // -------------------------------------------------------------------------
    // PRS-01: Writing Style (敬体・常体)
    // -------------------------------------------------------------------------
    private static void EvaluateWritingStyle(
        string text,
        int paragraphNumber,
        string partLocation,
        string excerpt,
        string filePath,
        ProseProofreadingConfig cfg,
        string targetStyle,
        List<DiagnosticItem> diagnostics)
    {
        int dm = 0, dd = 0;
        CountWritingStylesInParagraph(text, ref dm, ref dd);

        bool hasMismatch = targetStyle == "DesuMasu" ? dd > 0 : dm > 0;
        if (!hasMismatch) return;

        string converted = ConvertWritingStyle(text, targetStyle);
        bool canAutoFix = !string.Equals(text, converted, StringComparison.Ordinal);

        string targetLabel = targetStyle == "DesuMasu" ? "敬体（です・ます調）" : "常体（だ・である調）";
        string foundLabel = targetStyle == "DesuMasu" ? "常体（だ・である調）" : "敬体（です・ます調）";

        diagnostics.Add(new DiagnosticItem
        {
            FilePath = filePath,
            ParagraphIndex = paragraphNumber,
            PartLocation = partLocation,
            RuleId = "PRS-01",
            RuleName = "文体（敬体・常体）の混在",
            Severity = DiagnosticSeverity.Warning,
            Message = $"文書基準の{targetLabel}に対して、{foundLabel}の文末が混在しています",
            ExcerptText = excerpt,
            CanAutoFix = canAutoFix,
            IsSelected = canAutoFix && cfg.AutoFixWritingStyleMix,
            Comparisons =
            [
                new PropertyComparison
                {
                    PropertyName = "文体",
                    CurrentEffectiveValue = foundLabel,
                    ExpectedOrFixedValue = canAutoFix ? TruncateForComparison(converted) : $"{targetLabel}へ統一を推奨"
                }
            ],
            Fix = canAutoFix
                ? new FixDescriptor
                {
                    Kind = FixKind.UnifyWritingStyle,
                    StringParam1 = targetStyle
                }
                : null
        });
    }

    public static string ConvertWritingStyle(string text, string targetStyle)
    {
        if (string.IsNullOrEmpty(text)) return text;

        var map = string.Equals(targetStyle, "DaDearu", StringComparison.OrdinalIgnoreCase)
            ? ToDaDearuMap
            : ToDesuMasuMap;
        bool toDesuMasu = !string.Equals(targetStyle, "DaDearu", StringComparison.OrdinalIgnoreCase);

        var sb = new StringBuilder(text.Length + 16);
        int quoteDepth = 0;
        int i = 0;
        bool changed = false;

        while (i < text.Length)
        {
            char c = text[i];
            if (c is '「' or '『')
            {
                quoteDepth++;
                sb.Append(c);
                i++;
                continue;
            }
            if (c is '」' or '』')
            {
                if (quoteDepth > 0) quoteDepth--;
                sb.Append(c);
                i++;
                continue;
            }

            if (quoteDepth == 0 && c is '。' or '！' or '？')
            {
                // Inspect the tail of sb before punctuation
                string tail = sb.ToString();
                bool matched = false;

                foreach (var (from, to) in map)
                {
                    if (tail.EndsWith(from, StringComparison.Ordinal))
                    {
                        // Avoid turning "〜だ。" into "〜です。" via map; handled below for Kanji/Katakana+"だ"
                        sb.Length -= from.Length;
                        sb.Append(to);
                        changed = true;
                        matched = true;
                        break;
                    }
                }

                if (!matched && toDesuMasu && tail.Length >= 2 && tail[^1] == 'だ' && IsKanjiOrKatakana(tail[^2]))
                {
                    sb.Length -= 1;
                    sb.Append("です");
                    changed = true;
                }

                sb.Append(c);
                i++;
                continue;
            }

            sb.Append(c);
            i++;
        }

        return changed ? sb.ToString() : text;
    }

    private static void CountWritingStylesInParagraph(string text, ref int desuMasu, ref int daDearu)
    {
        if (text.AsSpan().IndexOfAny(SentenceEndChars) < 0) return;

        int quoteDepth = 0;
        int segStart = 0;

        for (int i = 0; i < text.Length; i++)
        {
            char c = text[i];
            if (c is '「' or '『') { quoteDepth++; continue; }
            if (c is '」' or '』') { if (quoteDepth > 0) quoteDepth--; continue; }

            if (quoteDepth == 0 && c is '。' or '！' or '？' or '!' or '?')
            {
                var sentence = text.AsSpan(segStart, i - segStart).Trim();
                if (sentence.Length >= 2)
                {
                    ClassifySentenceStyle(sentence, ref desuMasu, ref daDearu);
                }
                segStart = i + 1;
            }
        }
    }

    private static void ClassifySentenceStyle(ReadOnlySpan<char> sentence, ref int desuMasu, ref int daDearu)
    {
        foreach (var end in DesuMasuEndings)
        {
            if (sentence.EndsWith(end, StringComparison.Ordinal))
            {
                desuMasu++;
                return;
            }
        }

        foreach (var end in DaDearuEndings)
        {
            if (sentence.EndsWith(end, StringComparison.Ordinal))
            {
                daDearu++;
                return;
            }
        }

        if (sentence.Length >= 2 && sentence[^1] == 'だ' && IsKanjiOrKatakana(sentence[^2]))
        {
            daDearu++;
        }
    }

    // -------------------------------------------------------------------------
    // PRS-02: Orthography, Auxiliary Kanji, Katakana Bar, Custom Terms
    // -------------------------------------------------------------------------
    private static void EvaluateOrthographyAndTerms(
        string text,
        int paragraphNumber,
        string partLocation,
        string excerpt,
        string filePath,
        ProseProofreadingConfig cfg,
        ProseDocumentContext ctx,
        List<DiagnosticItem> diagnostics)
    {
        var rules = BuildOrthographyRules(cfg, ctx);
        if (rules.Count == 0) return;

        var matchedRules = new List<GuardedRule>();
        string updated = ApplyGuardedRules(text, rules, matchedRules);
        if (matchedRules.Count == 0 || string.Equals(text, updated, StringComparison.Ordinal)) return;

        string encoded = EncodeRules(matchedRules);
        var summaryPairs = matchedRules
            .Select(r => $"{r.Source}→{r.Target}")
            .Distinct(StringComparer.Ordinal)
            .Take(4);

        diagnostics.Add(new DiagnosticItem
        {
            FilePath = filePath,
            ParagraphIndex = paragraphNumber,
            PartLocation = partLocation,
            RuleId = "PRS-02",
            RuleName = "表記ゆれ・用語統一",
            Severity = DiagnosticSeverity.Info,
            Message = $"表記の統一候補を検出しました（{string.Join("、", summaryPairs)}）",
            ExcerptText = excerpt,
            CanAutoFix = true,
            IsSelected = cfg.AutoFixOrthographyAndTerms,
            Comparisons =
            [
                new PropertyComparison
                {
                    PropertyName = "表記・用語",
                    CurrentEffectiveValue = excerpt,
                    ExpectedOrFixedValue = TruncateForComparison(updated)
                }
            ],
            Fix = new FixDescriptor
            {
                Kind = FixKind.ApplyProseTermReplacement,
                StringParam1 = encoded
            }
        });
    }

    private static List<GuardedRule> BuildOrthographyRules(ProseProofreadingConfig cfg, ProseDocumentContext ctx)
    {
        var rules = new List<GuardedRule>();

        // 1. Custom dictionary (longest first)
        if (cfg.CustomTerms.Count > 0)
        {
            foreach (var entry in cfg.CustomTerms
                .Where(t => !string.IsNullOrEmpty(t.Source) && !string.Equals(t.Source, t.Target, StringComparison.Ordinal))
                .OrderByDescending(t => t.Source.Length))
            {
                rules.Add(new GuardedRule(entry.Source, entry.Target ?? "", "", ""));
            }
        }

        // 2. Intra-document variants
        if (cfg.DetectIntraDocumentVariants && ctx.VariantReplacements.Count > 0)
        {
            foreach (var kv in ctx.VariantReplacements.OrderByDescending(k => k.Key.Length))
            {
                rules.Add(new GuardedRule(kv.Key, kv.Value, "", ""));
            }
        }

        // 3. Auxiliary kanji -> hiragana
        if (cfg.OpenAuxiliaryKanjiToHiragana)
        {
            rules.AddRange(AuxiliaryKanjiRules);
        }

        // 4. Katakana prolonged sound mark
        if (cfg.UnifyKatakanaProlongedSound)
        {
            bool withBar = !string.Equals(cfg.KatakanaBarStyle, "WithoutBar", StringComparison.OrdinalIgnoreCase);
            foreach (var (stem, forbiddenNext) in KatakanaStems)
            {
                if (withBar)
                    rules.Add(new GuardedRule(stem, stem + "ー", "", forbiddenNext));
                else
                    rules.Add(new GuardedRule(stem + "ー", stem, "", ""));
            }
        }

        return rules;
    }

    // -------------------------------------------------------------------------
    // PRS-03: Bracket / Quote Pairing
    // -------------------------------------------------------------------------
    private static void EvaluateBracketPairing(
        string text,
        int paragraphNumber,
        string partLocation,
        string excerpt,
        string filePath,
        List<DiagnosticItem> diagnostics)
    {
        var stack = new Stack<char>();
        int startIdx = 0;

        // Ignore leading list marker like "1) " or "ア）" at start of paragraph
        int trimmedStart = 0;
        while (trimmedStart < text.Length && (text[trimmedStart] == ' ' || text[trimmedStart] == '　'))
            trimmedStart++;
        int markerEnd = trimmedStart;
        while (markerEnd < text.Length && markerEnd - trimmedStart < 4 && char.IsLetterOrDigit(text[markerEnd]))
            markerEnd++;
        if (markerEnd > trimmedStart && markerEnd < text.Length && text[markerEnd] is ')' or '）')
            startIdx = markerEnd + 1;

        string? issue = null;

        for (int i = startIdx; i < text.Length; i++)
        {
            char c = text[i];
            switch (c)
            {
                case '「':
                case '『':
                case '（':
                case '(':
                case '【':
                case '［':
                    stack.Push(c);
                    break;

                case '」':
                case '』':
                case '）':
                case ')':
                case '】':
                case '］':
                    char expectedOpen = c switch
                    {
                        '」' => '「',
                        '』' => '『',
                        '）' => '（',
                        ')' => '(',
                        '】' => '【',
                        _ => '［'
                    };
                    if (stack.Count == 0)
                    {
                        issue = $"対応する開き括弧のない '{c}' があります";
                    }
                    else if (stack.Peek() != expectedOpen)
                    {
                        issue = $"括弧の入れ子または種類が一致していません（'{stack.Peek()}' に対して '{c}'）";
                    }
                    else
                    {
                        stack.Pop();
                    }
                    break;
            }

            if (issue is not null) break;
        }

        if (issue is null && stack.Count > 0)
        {
            issue = $"閉じられていない括弧 '{stack.Peek()}' があります";
        }

        if (issue is null) return;

        diagnostics.Add(new DiagnosticItem
        {
            FilePath = filePath,
            ParagraphIndex = paragraphNumber,
            PartLocation = partLocation,
            RuleId = "PRS-03",
            RuleName = "括弧・引用符の対応不一致",
            Severity = DiagnosticSeverity.Warning,
            Message = issue,
            ExcerptText = excerpt,
            CanAutoFix = false,
            IsSelected = false,
            Comparisons =
            [
                new PropertyComparison
                {
                    PropertyName = "括弧対応",
                    CurrentEffectiveValue = issue,
                    ExpectedOrFixedValue = "開き括弧と閉じ括弧を正しく対応させる"
                }
            ]
        });
    }

    // -------------------------------------------------------------------------
    // PRS-04: Grammar Misuse, Ra-nuki / I-nuki, Tautology, Redundancy
    // -------------------------------------------------------------------------
    private static void EvaluateGrammarAndRedundancy(
        string text,
        int paragraphNumber,
        string partLocation,
        string excerpt,
        string filePath,
        ProseProofreadingConfig cfg,
        List<DiagnosticItem> diagnostics)
    {
        var rules = new List<GuardedRule>();
        if (cfg.DetectRaNukiAndINuki)
        {
            foreach (var (w, c) in RaNukiINukiRules)
                rules.Add(new GuardedRule(w, c, "", ""));
        }
        if (cfg.DetectTautology)
        {
            foreach (var (w, c) in TautologyRules)
                rules.Add(new GuardedRule(w, c, "", ""));
        }
        if (cfg.DetectRedundantExpressions)
        {
            foreach (var (w, c) in RedundantRules)
                rules.Add(new GuardedRule(w, c, "", ""));
        }

        if (rules.Count == 0) return;

        var matched = new List<GuardedRule>();
        string updated = ApplyGuardedRules(text, rules, matched);
        if (matched.Count == 0 || string.Equals(text, updated, StringComparison.Ordinal)) return;

        var pairs = matched.Select(r => $"{r.Source}→{r.Target}").Distinct(StringComparer.Ordinal).Take(4);

        diagnostics.Add(new DiagnosticItem
        {
            FilePath = filePath,
            ParagraphIndex = paragraphNumber,
            PartLocation = partLocation,
            RuleId = "PRS-04",
            RuleName = "誤用・抜き言葉・重言・冗長表現",
            Severity = DiagnosticSeverity.Warning,
            Message = $"ら抜き言葉・重言または冗長表現を検出しました（{string.Join("、", pairs)}）",
            ExcerptText = excerpt,
            CanAutoFix = true,
            IsSelected = cfg.AutoFixGrammarAndRedundancy,
            Comparisons =
            [
                new PropertyComparison
                {
                    PropertyName = "文章表現",
                    CurrentEffectiveValue = excerpt,
                    ExpectedOrFixedValue = TruncateForComparison(updated)
                }
            ],
            Fix = new FixDescriptor
            {
                Kind = FixKind.FixGrammarAndRedundancy,
                StringParam1 = EncodeRules(matched)
            }
        });
    }

    // -------------------------------------------------------------------------
    // PRS-05: Readability (Long sentence, commas, "の" chain, Kanji cluster)
    // -------------------------------------------------------------------------
    private static void EvaluateReadability(
        string text,
        int paragraphNumber,
        string partLocation,
        string excerpt,
        string filePath,
        ProseProofreadingConfig cfg,
        List<DiagnosticItem> diagnostics)
    {
        int maxLen = 0;
        int maxCommas = 0;

        int segStart = 0;
        for (int i = 0; i <= text.Length; i++)
        {
            bool isEnd = i == text.Length || text[i] is '。' or '！' or '？';
            if (!isEnd) continue;

            var seg = text.AsSpan(segStart, i - segStart).Trim();
            if (seg.Length > 0)
            {
                if (seg.Length > maxLen) maxLen = seg.Length;
                int commas = CountCommas(seg);
                if (commas > maxCommas) maxCommas = commas;
            }
            segStart = i + 1;
        }

        int maxNoChain = CountMaxConsecutiveNoParticles(text);
        int maxKanjiRun = CountMaxConsecutiveKanji(text);

        var reasons = new List<string>();
        var comps = new List<PropertyComparison>();

        if (maxLen > cfg.MaxSentenceLength)
        {
            reasons.Add($"1文が長い ({maxLen}文字)");
            comps.Add(new PropertyComparison
            {
                PropertyName = "1文の長さ",
                CurrentEffectiveValue = $"{maxLen} 文字",
                ExpectedOrFixedValue = $"{cfg.MaxSentenceLength} 文字以内を推奨"
            });
        }
        if (maxCommas > cfg.MaxCommasPerSentence)
        {
            reasons.Add($"読点過多 ({maxCommas}個)");
            comps.Add(new PropertyComparison
            {
                PropertyName = "1文内の読点数",
                CurrentEffectiveValue = $"{maxCommas} 個",
                ExpectedOrFixedValue = $"{cfg.MaxCommasPerSentence} 個以内を推奨"
            });
        }
        if (maxNoChain >= cfg.MaxConsecutiveNoParticles)
        {
            reasons.Add($"「の」連続 ({maxNoChain}回)");
            comps.Add(new PropertyComparison
            {
                PropertyName = "助詞「の」の連続",
                CurrentEffectiveValue = $"連続 {maxNoChain} 回",
                ExpectedOrFixedValue = $"{cfg.MaxConsecutiveNoParticles - 1} 回以内へ分割推奨"
            });
        }
        if (maxKanjiRun > cfg.MaxConsecutiveKanji)
        {
            reasons.Add($"漢字連続 ({maxKanjiRun}文字)");
            comps.Add(new PropertyComparison
            {
                PropertyName = "漢字の連続文字数",
                CurrentEffectiveValue = $"{maxKanjiRun} 文字",
                ExpectedOrFixedValue = $"{cfg.MaxConsecutiveKanji} 文字以内を推奨"
            });
        }

        if (reasons.Count == 0) return;

        diagnostics.Add(new DiagnosticItem
        {
            FilePath = filePath,
            ParagraphIndex = paragraphNumber,
            PartLocation = partLocation,
            RuleId = "PRS-05",
            RuleName = "可読性チェック（長文・読点・漢字連続）",
            Severity = DiagnosticSeverity.Info,
            Message = $"読みにくさの要因を検出しました（{string.Join(" / ", reasons)}）",
            ExcerptText = excerpt,
            CanAutoFix = false,
            IsSelected = false,
            Comparisons = comps
        });
    }

    // -------------------------------------------------------------------------
    // PRS-06: Platform-Dependent Chars & Circled Numbers
    // -------------------------------------------------------------------------
    private static void EvaluatePlatformChars(
        string text,
        int paragraphNumber,
        string partLocation,
        string excerpt,
        string filePath,
        ProseProofreadingConfig cfg,
        List<DiagnosticItem> diagnostics)
    {
        string expanded = ExpandPlatformDependentChars(text, cfg.ExpandCircledNumbers, cfg.ExpandRomanNumerals);
        if (string.Equals(text, expanded, StringComparison.Ordinal)) return;

        diagnostics.Add(new DiagnosticItem
        {
            FilePath = filePath,
            ParagraphIndex = paragraphNumber,
            PartLocation = partLocation,
            RuleId = "PRS-06",
            RuleName = "環境依存文字・丸数字の展開",
            Severity = DiagnosticSeverity.Warning,
            Message = "環境依存文字（丸数字・組文字・単位記号・ローマ数字等）が含まれています",
            ExcerptText = excerpt,
            CanAutoFix = true,
            IsSelected = cfg.AutoFixPlatformDependentChars,
            Comparisons =
            [
                new PropertyComparison
                {
                    PropertyName = "環境依存文字",
                    CurrentEffectiveValue = excerpt,
                    ExpectedOrFixedValue = TruncateForComparison(expanded)
                }
            ],
            Fix = new FixDescriptor
            {
                Kind = FixKind.ExpandPlatformDependentChars,
                IntParam1 = cfg.ExpandCircledNumbers ? 1 : 0,
                IntParam2 = cfg.ExpandRomanNumerals ? 1 : 0
            }
        });
    }

    public static string ExpandPlatformDependentChars(string text, bool expandCircledNumbers, bool expandRomanNumerals)
    {
        if (string.IsNullOrEmpty(text) || !ContainsPotentialPlatformChar(text)) return text;

        StringBuilder? sb = null;
        for (int i = 0; i < text.Length; i++)
        {
            char c = text[i];
            string? rep = null;

            if (PlatformCharMap.TryGetValue(c, out var mapped))
            {
                rep = mapped;
            }
            else if (expandCircledNumbers && c is >= '\u2460' and <= '\u2473') // ①..⑳
            {
                rep = $"({c - '\u2460' + 1})";
            }
            else if (expandCircledNumbers && c is >= '\u3251' and <= '\u325F') // ㉑..㉟
            {
                rep = $"({c - '\u3251' + 21})";
            }
            else if (expandRomanNumerals && c is >= '\u2160' and <= '\u216B') // Ⅰ..Ⅻ
            {
                rep = RomanUpper[c - '\u2160'];
            }
            else if (expandRomanNumerals && c is >= '\u2170' and <= '\u217B') // ⅰ..ⅻ
            {
                rep = RomanLower[c - '\u2170'];
            }

            if (rep is not null)
            {
                sb ??= new StringBuilder(text, 0, i, text.Length + 16);
                sb.Append(rep);
            }
            else if (sb is not null)
            {
                sb.Append(c);
            }
        }

        return sb?.ToString() ?? text;
    }

    // -------------------------------------------------------------------------
    // Shared Encoded Replacement Helpers (used by RuleEngine & DocumentWriter)
    // -------------------------------------------------------------------------
    public static string ApplyEncodedReplacements(string text, string encodedRules)
    {
        if (string.IsNullOrEmpty(text) || string.IsNullOrEmpty(encodedRules)) return text;
        var rules = DecodeRules(encodedRules);
        if (rules.Count == 0) return text;
        return ApplyGuardedRules(text, rules, null);
    }

    private static string ApplyGuardedRules(string text, IReadOnlyList<GuardedRule> rules, List<GuardedRule>? matchedRules)
    {
        string current = text;
        foreach (var rule in rules)
        {
            if (string.IsNullOrEmpty(rule.Source) || !current.Contains(rule.Source, StringComparison.Ordinal))
                continue;

            var replaced = ReplaceWithGuards(current, rule, out bool anyReplaced);
            if (anyReplaced)
            {
                current = replaced;
                matchedRules?.Add(rule);
            }
        }
        return current;
    }

    private static string ReplaceWithGuards(string text, GuardedRule rule, out bool anyReplaced)
    {
        anyReplaced = false;
        int idx = text.IndexOf(rule.Source, StringComparison.Ordinal);
        if (idx < 0) return text;

        StringBuilder? sb = null;
        int pos = 0;

        while (idx >= 0)
        {
            bool prevBlocked = !string.IsNullOrEmpty(rule.ForbiddenPrevChars) &&
                               idx > 0 &&
                               rule.ForbiddenPrevChars.Contains(text[idx - 1]);

            int afterIdx = idx + rule.Source.Length;
            bool nextBlocked = !string.IsNullOrEmpty(rule.ForbiddenNextChars) &&
                               afterIdx < text.Length &&
                               rule.ForbiddenNextChars.Contains(text[afterIdx]);

            if (!prevBlocked && !nextBlocked)
            {
                sb ??= new StringBuilder(text.Length);
                sb.Append(text, pos, idx - pos);
                sb.Append(rule.Target);
                pos = afterIdx;
                anyReplaced = true;
                idx = text.IndexOf(rule.Source, pos, StringComparison.Ordinal);
            }
            else
            {
                idx = text.IndexOf(rule.Source, idx + 1, StringComparison.Ordinal);
            }
        }

        if (!anyReplaced || sb is null) return text;
        sb.Append(text, pos, text.Length - pos);
        return sb.ToString();
    }

    private static string EncodeRules(IReadOnlyList<GuardedRule> rules)
    {
        var sb = new StringBuilder();
        foreach (var r in rules)
        {
            if (sb.Length > 0) sb.Append('\n');
            sb.Append(r.Source.Replace("\t", " ").Replace("\n", " "))
              .Append('\t')
              .Append(r.Target.Replace("\t", " ").Replace("\n", " "))
              .Append('\t')
              .Append(r.ForbiddenPrevChars)
              .Append('\t')
              .Append(r.ForbiddenNextChars);
        }
        return sb.ToString();
    }

    private static List<GuardedRule> DecodeRules(string encoded)
    {
        var list = new List<GuardedRule>();
        foreach (var line in encoded.Split('\n', StringSplitOptions.RemoveEmptyEntries))
        {
            var parts = line.Split('\t');
            if (parts.Length >= 2)
            {
                string fp = parts.Length >= 3 ? parts[2] : "";
                string fn = parts.Length >= 4 ? parts[3] : "";
                list.Add(new GuardedRule(parts[0], parts[1], fp, fn));
            }
        }
        return list;
    }

    // -------------------------------------------------------------------------
    // Fast Character Scans
    // -------------------------------------------------------------------------
    private static bool ContainsPotentialPlatformChar(string text)
    {
        for (int i = 0; i < text.Length; i++)
        {
            char c = text[i];
            if (c >= '\u2116' && (c <= '\u217F' || c is >= '\u2460' and <= '\u2473' || c is >= '\u3200' and <= '\u33FF'))
            {
                return true;
            }
        }
        return false;
    }

    private static int CountOccurrences(string text, string term)
    {
        int count = 0;
        int idx = 0;
        while ((idx = text.IndexOf(term, idx, StringComparison.Ordinal)) >= 0)
        {
            count++;
            idx += term.Length;
        }
        return count;
    }

    private static int CountCommas(ReadOnlySpan<char> seg)
    {
        int count = 0;
        int idx = 0;
        while (idx < seg.Length)
        {
            int found = seg[idx..].IndexOfAny(CommaChars);
            if (found < 0) break;
            count++;
            idx += found + 1;
        }
        return count;
    }

    private static int CountMaxConsecutiveNoParticles(string text)
    {
        if (!text.Contains('の')) return 0;

        int maxChain = 0;
        int currentChain = 0;
        int segLen = 0;

        for (int i = 0; i < text.Length; i++)
        {
            char c = text[i];
            if (c == 'の')
            {
                bool isDemonstrative = segLen == 1 && i > 0 && text[i - 1] is 'こ' or 'そ' or 'あ' or 'ど';
                if (segLen is >= 1 and <= 15 && !isDemonstrative)
                {
                    currentChain++;
                    if (currentChain > maxChain) maxChain = currentChain;
                }
                else
                {
                    currentChain = 0;
                }
                segLen = 0;
            }
            else if (c is '。' or '、' or '，' or '．' or '！' or '？' or '「' or '」' or '『' or '』' or '（' or '）' or '(' or ')' or
                     'は' or 'が' or 'を' or 'に' or 'で' or 'と' or 'へ' or 'や' or 'も' or ' ' or '　')
            {
                currentChain = 0;
                segLen = 0;
            }
            else
            {
                segLen++;
                if (segLen > 15)
                {
                    currentChain = 0;
                }
            }
        }

        return maxChain;
    }

    private static int CountMaxConsecutiveKanji(string text)
    {
        int max = 0;
        int cur = 0;
        for (int i = 0; i < text.Length; i++)
        {
            char c = text[i];
            if (c is >= '\u4E00' and <= '\u9FFF')
            {
                cur++;
                if (cur > max) max = cur;
            }
            else
            {
                cur = 0;
            }
        }
        return max;
    }

    private static bool IsKanjiOrKatakana(char c) =>
        (c is >= '\u4E00' and <= '\u9FFF') || (c is >= '\u30A0' and <= '\u30FF');

    private static string TruncateForComparison(string text) =>
        text.Length > 60 ? text[..60] + "..." : text;
}
