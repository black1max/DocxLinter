using System.Diagnostics;
using System.Globalization;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxLinter.Core.Models;

namespace DocxLinter.Core.Engine;

public sealed class RuleEngine
{
    private static readonly Regex PseudoHeadingNumberRegex = new(
        @"^\s*(?:第[0-9０-９]+章|[0-9０-９]+(?:\.[0-9０-９]+){0,2}[\.\s　])",
        RegexOptions.Compiled);

    private static readonly Regex ManualHeadingPrefixRegex = new(
        @"^\s*(?:第\s*[0-9０-９]+\s*章\s*|[0-9０-９]+(?:\.[0-9０-９]+)*\.?[\s　]+)",
        RegexOptions.Compiled);

    private static readonly Regex DuplicateStyleNameRegex = new(
        @"^(?:Normal|標準|Heading[1-9]|見出し[1-9]).*[0-9]+$|^style\s*\+",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    public AnalysisResult Analyze(WordprocessingDocument doc, string filePath, LinterProfile profile)
    {
        var sw = Stopwatch.StartNew();
        var result = new AnalysisResult
        {
            FilePath = filePath,
            ProfileName = profile.ProfileName
        };

        var mainPart = doc.MainDocumentPart;
        var body = mainPart?.Document?.Body;
        if (mainPart is null || body is null)
        {
            sw.Stop();
            result.ElapsedMilliseconds = sw.ElapsedMilliseconds;
            return result;
        }

        var numbering = new NumberingResolver(mainPart);
        var styleResolver = new StyleHierarchyResolver(mainPart, numbering);

        // Single-pass indexing of body paragraphs
        var bodyParagraphs = body.Descendants<Paragraph>().ToList();
        var bodyStyles = new List<EffectiveParagraphStyle>(bodyParagraphs.Count);
        var bodyProtections = new List<ParagraphProtectionInfo>(bodyParagraphs.Count);
        var usedStyleIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        for (int i = 0; i < bodyParagraphs.Count; i++)
        {
            var p = bodyParagraphs[i];
            var prot = OpenXmlHelpers.AnalyzeProtection(p);
            var st = styleResolver.ResolveParagraph(p);
            bodyProtections.Add(prot);
            bodyStyles.Add(st);
            if (!string.IsNullOrEmpty(st.StyleId))
            {
                usedStyleIds.Add(st.StyleId);
            }
        }

        result.TotalParagraphs = bodyParagraphs.Count;

        // 1. Style-level rules (STY-03, STY-04, PAR-03 on Heading styles)
        EvaluateStyleLevelRules(mainPart, styleResolver, usedStyleIds, profile, filePath, result.Diagnostics);

        // 2. Figure & Cross-Ref resolution (FIG-01..FIG-05)
        var figResolution = new CaptionAndCrossRefResolver().Resolve(
            bodyParagraphs, bodyStyles, bodyProtections, profile.Rules.Figures, numbering);
        result.TotalFigures = figResolution.Figures.Count;
        result.FigureMappings.AddRange(figResolution.Figures.Select(f => f.Entry));
        EmitFigureDiagnostics(figResolution, profile, filePath, result.Diagnostics);

        // 3. Paragraph-by-paragraph rules (IND-*, STY-01/02, STR-*, PAR-01/02/03)
        EvaluateParagraphRules(
            bodyParagraphs, bodyStyles, bodyProtections,
            styleResolver, numbering, profile, filePath, result.Diagnostics);

        // 4. Optional Header / Footer scan if enabled
        if (!profile.Options.IgnoreHeadersAndFooters)
        {
            EvaluateHeaderFooterRules(mainPart, styleResolver, profile, filePath, result.Diagnostics);
        }

        // 5. Build Document Outline Tree (Chapters/Headings + Figures + Violation counts)
        BuildOutlineTree(bodyParagraphs, bodyStyles, figResolution, result);

        sw.Stop();
        result.ElapsedMilliseconds = sw.ElapsedMilliseconds;
        return result;
    }

    private static void EvaluateStyleLevelRules(
        MainDocumentPart mainPart,
        StyleHierarchyResolver styleResolver,
        HashSet<string> usedStyleIds,
        LinterProfile profile,
        string filePath,
        List<DiagnosticItem> diagnostics)
    {
        var styles = mainPart.StyleDefinitionsPart?.Styles;
        if (styles is null) return;

        // STY-03: Unused / duplicate styles
        if (profile.Rules.StyleCleanup.CleanUnusedAndDuplicateStyles)
        {
            var dupStyleIds = new List<string>();
            foreach (var st in styles.Elements<Style>())
            {
                var id = st.StyleId?.Value;
                if (string.IsNullOrEmpty(id)) continue;
                var name = st.StyleName?.Val?.Value ?? id;
                bool isBuiltIn = st.Default?.Value == true ||
                                 id.Equals("Normal", StringComparison.OrdinalIgnoreCase) ||
                                 id.StartsWith("Heading", StringComparison.OrdinalIgnoreCase) ||
                                 id.Equals("Caption", StringComparison.OrdinalIgnoreCase);

                if (!isBuiltIn && (DuplicateStyleNameRegex.IsMatch(id) || DuplicateStyleNameRegex.IsMatch(name) || !usedStyleIds.Contains(id)))
                {
                    if (!usedStyleIds.Contains(id) || DuplicateStyleNameRegex.IsMatch(id) || DuplicateStyleNameRegex.IsMatch(name))
                    {
                        dupStyleIds.Add(id);
                    }
                }
            }

            if (dupStyleIds.Count > 0)
            {
                diagnostics.Add(new DiagnosticItem
                {
                    FilePath = filePath,
                    ParagraphIndex = 0,
                    PartLocation = "Style",
                    RuleId = "STY-03",
                    RuleName = "未使用・重複スタイルの整理",
                    Severity = DiagnosticSeverity.Info,
                    Message = $"未使用または重複した一時スタイルが {dupStyleIds.Count} 件あります ({string.Join(", ", dupStyleIds.Take(3))})",
                    ExcerptText = string.Join(", ", dupStyleIds),
                    CanAutoFix = true,
                    IsSelected = profile.Rules.StyleCleanup.AutoFixDuplicateStyles,
                    Comparisons =
                    [
                        new PropertyComparison
                        {
                            PropertyName = "スタイル定義数",
                            CurrentEffectiveValue = $"不要/重複 {dupStyleIds.Count} 件",
                            ExpectedOrFixedValue = "標準スタイルへ統合・削除"
                        }
                    ],
                    Fix = new FixDescriptor
                    {
                        Kind = FixKind.ConsolidateDuplicateStyles,
                        StringParam1 = string.Join("|", dupStyleIds)
                    }
                });
            }
        }

        // STY-04: Sync with template styles
        if (profile.Rules.StyleCleanup.SyncWithTemplateStyles && profile.TemplateStyles.Count > 0)
        {
            foreach (var tpl in profile.TemplateStyles)
            {
                var targetId = styleResolver.ResolveTargetStyleId(tpl.CanonicalKey ?? tpl.StyleId);
                if (!styleResolver.StylesById.ContainsKey(targetId)) continue;

                var current = styleResolver.ResolveStyleOnly(targetId);
                bool differs = (tpl.FirstLineChars.HasValue && current.StyleFirstLineChars != tpl.FirstLineChars) ||
                               (tpl.LeftChars.HasValue && current.StyleLeftChars != tpl.LeftChars) ||
                               (tpl.KeepNext.HasValue && current.StyleKeepNext != tpl.KeepNext.Value) ||
                               (tpl.SpacingAfterTwips.HasValue && current.StyleSpacingAfterTwips != tpl.SpacingAfterTwips);

                if (differs)
                {
                    diagnostics.Add(new DiagnosticItem
                    {
                        FilePath = filePath,
                        ParagraphIndex = 0,
                        PartLocation = "Style",
                        RuleId = "STY-04",
                        RuleName = "スタイル定義の同期",
                        Severity = DiagnosticSeverity.Warning,
                        Message = $"スタイル '{targetId}' の定義が基準テンプレートと異なります",
                        ExcerptText = $"StyleId={targetId}",
                        CanAutoFix = true,
                        IsSelected = profile.Rules.StyleCleanup.AutoFixTemplateSync,
                        Comparisons =
                        [
                            new PropertyComparison
                            {
                                PropertyName = $"スタイル({targetId})",
                                CurrentEffectiveValue = $"字下げ={current.StyleFirstLineChars ?? 0}, KeepNext={current.StyleKeepNext}",
                                ExpectedOrFixedValue = $"字下げ={tpl.FirstLineChars ?? 0}, KeepNext={tpl.KeepNext ?? false}"
                            }
                        ],
                        Fix = new FixDescriptor
                        {
                            Kind = FixKind.SyncStyleWithTemplate,
                            TargetStyleId = targetId,
                            StyleSnapshot = tpl
                        }
                    });
                }
            }
        }

        // PAR-03: KeepNext on used Heading styles
        if (profile.Rules.ParagraphCleanup.RequireHeadingKeepNext)
        {
            for (int lvl = 1; lvl <= 4; lvl++)
            {
                var key = $"Heading{lvl}";
                var actualId = styleResolver.ResolveTargetStyleId(key);
                if (!styleResolver.StylesById.ContainsKey(actualId)) continue;
                if (!usedStyleIds.Contains(actualId)) continue;

                var eff = styleResolver.ResolveStyleOnly(actualId);
                if (!eff.StyleKeepNext)
                {
                    diagnostics.Add(new DiagnosticItem
                    {
                        FilePath = filePath,
                        ParagraphIndex = 0,
                        PartLocation = "Style",
                        RuleId = "PAR-03",
                        RuleName = "見出しの孤立防止設定",
                        Severity = DiagnosticSeverity.Warning,
                        Message = $"見出しスタイル '{actualId}' に「次の段落と分離しない (keepNext)」が未設定です",
                        ExcerptText = $"StyleId={actualId}",
                        CanAutoFix = true,
                        IsSelected = profile.Rules.ParagraphCleanup.AutoFixHeadingKeepNext,
                        Comparisons =
                        [
                            new PropertyComparison
                            {
                                PropertyName = $"{actualId}.KeepNext",
                                CurrentEffectiveValue = "false",
                                ExpectedOrFixedValue = "true"
                            }
                        ],
                        Fix = new FixDescriptor
                        {
                            Kind = FixKind.AddHeadingKeepNext,
                            TargetStyleId = actualId
                        }
                    });
                }
            }
        }
    }

    private static void EvaluateParagraphRules(
        IReadOnlyList<Paragraph> paragraphs,
        IReadOnlyList<EffectiveParagraphStyle> styles,
        IReadOnlyList<ParagraphProtectionInfo> protections,
        StyleHierarchyResolver styleResolver,
        NumberingResolver numbering,
        LinterProfile profile,
        string filePath,
        List<DiagnosticItem> diagnostics)
    {
        var styleRuleLookup = profile.Rules.StyleRules
            .ToDictionary(r => r.TargetStyleId, r => r, StringComparer.OrdinalIgnoreCase);

        int? primaryBulletNumId = numbering.FindPrimaryBulletNumId();
        var observedBulletNumIds = new HashSet<int>();
        int? prevHeadingLevel = null;
        int consecutiveEmpty = 0;

        for (int i = 0; i < paragraphs.Count; i++)
        {
            var p = paragraphs[i];
            var st = styles[i];
            var prot = protections[i];
            int pNum = i + 1;

            if (prot.IsInsideTable && profile.Options.IgnoreTables) continue;
            if (prot.IsInsideTextBox && profile.Options.IgnoreTextBoxes) continue;
            if (prot.IsProtectedFromAutoFix) continue;

            bool isEmpty = OpenXmlHelpers.IsEmptyParagraph(p);
            string plainText = isEmpty ? "" : OpenXmlHelpers.GetParagraphPlainText(p);
            string excerpt = isEmpty ? "(空段落)" : OpenXmlHelpers.GetTruncatedExcerpt(p);
            string partLoc = prot.IsInsideTable ? "Table" : "Body";

            // PAR-01: Empty paragraphs
            if (isEmpty)
            {
                consecutiveEmpty++;
                if (profile.Rules.EmptyParagraphs.Enabled &&
                    consecutiveEmpty > profile.Rules.EmptyParagraphs.MaxConsecutiveAllowed)
                {
                    diagnostics.Add(new DiagnosticItem
                    {
                        FilePath = filePath,
                        ParagraphIndex = pNum,
                        PartLocation = partLoc,
                        RuleId = "PAR-01",
                        RuleName = "空行による余白調整",
                        Severity = DiagnosticSeverity.Warning,
                        Message = $"余白調整のための連続空行（{consecutiveEmpty}行目）を検出しました",
                        ExcerptText = "(空段落)",
                        CanAutoFix = true,
                        IsSelected = profile.Rules.EmptyParagraphs.AutoFix,
                        Comparisons =
                        [
                            new PropertyComparison
                            {
                                PropertyName = "空段落",
                                CurrentEffectiveValue = $"連続 {consecutiveEmpty} 行",
                                ExpectedOrFixedValue = $"削除して段落後間隔({profile.Rules.EmptyParagraphs.ReplacementSpacingAfterTwips} twips)へ置換"
                            }
                        ],
                        Fix = new FixDescriptor
                        {
                            Kind = FixKind.RemoveExcessEmptyParagraph,
                            IntParam1 = profile.Rules.EmptyParagraphs.ReplacementSpacingAfterTwips
                        }
                    });
                }
                continue;
            }
            consecutiveEmpty = 0;

            bool skipBodyIndent = prot.HasDrawing && profile.Options.ProtectParagraphsWithDrawingsFromBodyIndent;

            // IND-01: Pseudo-indent (leading full-width spaces, repeated spaces, or tabs)
            if (!skipBodyIndent && profile.Rules.PseudoIndent.Enabled && !st.HeadingLevel.HasValue)
            {
                var (hasPseudo, desc, leadingCount) = DetectPseudoIndent(p, profile.Rules.PseudoIndent);
                if (hasPseudo)
                {
                    int targetChars = st.StyleFirstLineChars ?? profile.Rules.PseudoIndent.ConvertToFirstLineChars;
                    diagnostics.Add(new DiagnosticItem
                    {
                        FilePath = filePath,
                        ParagraphIndex = pNum,
                        PartLocation = partLoc,
                        RuleId = "IND-01",
                        RuleName = "擬似インデント検出・変換",
                        Severity = DiagnosticSeverity.Warning,
                        Message = $"行頭に手動字下げ（{desc}）があります",
                        ExcerptText = excerpt,
                        CanAutoFix = true,
                        IsSelected = profile.Rules.PseudoIndent.AutoFix,
                        Comparisons =
                        [
                            new PropertyComparison
                            {
                                PropertyName = "先頭字下げ",
                                CurrentEffectiveValue = desc,
                                ExpectedOrFixedValue = $"FirstLineChars={targetChars} ({targetChars / 100.0:0.##}字)"
                            }
                        ],
                        Fix = new FixDescriptor
                        {
                            Kind = FixKind.RemovePseudoIndentAndSetFirstLine,
                            IntParam1 = st.StyleFirstLineChars.HasValue && st.StyleFirstLineChars.Value > 0 ? 0 : profile.Rules.PseudoIndent.ConvertToFirstLineChars
                        }
                    });
                }
            }

            // IND-02: Indentation unit unification / snap
            if (!skipBodyIndent && profile.Rules.IndentNormalization.UnifyUnitsEnabled &&
                p.ParagraphProperties?.Indentation is { } directInd)
            {
                var step = Math.Max(25, profile.Rules.IndentNormalization.SnapStepChars);
                bool hasTwipsOnlyFirstLine = !string.IsNullOrEmpty(directInd.FirstLine?.Value) && directInd.FirstLineChars is null;
                bool offGridFirstLine = directInd.FirstLineChars?.Value is int fc && fc > 0 && (fc % step) != 0;
                bool offGridLeft = directInd.LeftChars?.Value is int lc && lc > 0 && (lc % step) != 0;

                if (hasTwipsOnlyFirstLine || offGridFirstLine || offGridLeft)
                {
                    int currentFc = st.FirstLineChars ?? OpenXmlHelpers.TwipsToChars(st.FirstLineTwips, st.FontSizePt);
                    int snappedFc = currentFc > 0 ? (int)Math.Round(currentFc / (double)step) * step : 0;
                    int currentLc = st.LeftChars ?? OpenXmlHelpers.TwipsToChars(st.LeftTwips, st.FontSizePt);
                    int snappedLc = currentLc > 0 ? (int)Math.Round(currentLc / (double)step) * step : 0;

                    diagnostics.Add(new DiagnosticItem
                    {
                        FilePath = filePath,
                        ParagraphIndex = pNum,
                        PartLocation = partLoc,
                        RuleId = "IND-02",
                        RuleName = "インデント単位の統一",
                        Severity = DiagnosticSeverity.Info,
                        Message = "インデント単位の混在（Twips直接指定）または端数ズレを検出しました",
                        ExcerptText = excerpt,
                        CanAutoFix = true,
                        IsSelected = profile.Rules.IndentNormalization.UnifyUnitsAutoFix,
                        Comparisons =
                        [
                            new PropertyComparison
                            {
                                PropertyName = "インデント単位",
                                CurrentEffectiveValue = $"FirstLine={st.FirstLineTwips}twips / FirstLineChars={st.FirstLineChars?.ToString() ?? "未設定"}",
                                ExpectedOrFixedValue = $"FirstLineChars={snappedFc}, LeftChars={snappedLc}"
                            }
                        ],
                        Fix = new FixDescriptor
                        {
                            Kind = FixKind.NormalizeIndentUnits,
                            IntParam1 = snappedFc,
                            IntParam2 = snappedLc
                        }
                    });
                }
            }

            // IND-03: Hanging indent alignment on lists / hanging paragraphs
            if (!skipBodyIndent && profile.Rules.IndentNormalization.HangingIndentEnabled &&
                (st.IsBulletList || st.IsNumberedList || st.HangingTwips > 0))
            {
                int expectedLeft = st.LeftTwips > 0 ? st.LeftTwips : profile.Rules.IndentNormalization.DefaultHangingTwips;
                int expectedHanging = st.HangingTwips > 0 ? st.HangingTwips : profile.Rules.IndentNormalization.DefaultHangingTwips;
                int? tabPos = p.ParagraphProperties?.Tabs?.Elements<TabStop>().FirstOrDefault()?.Position?.Value ?? st.NumberingTabStopTwips;

                bool mismatch = st.LeftTwips != expectedLeft ||
                                st.HangingTwips != expectedHanging ||
                                (tabPos.HasValue && Math.Abs(tabPos.Value - expectedLeft) > 20) ||
                                (st.HangingTwips > 0 && !tabPos.HasValue);

                if (mismatch)
                {
                    diagnostics.Add(new DiagnosticItem
                    {
                        FilePath = filePath,
                        ParagraphIndex = pNum,
                        PartLocation = partLoc,
                        RuleId = "IND-03",
                        RuleName = "ぶら下げインデント整合",
                        Severity = DiagnosticSeverity.Warning,
                        Message = "ぶら下げインデントとタブストップ位置が一致していません",
                        ExcerptText = excerpt,
                        CanAutoFix = true,
                        IsSelected = profile.Rules.IndentNormalization.HangingIndentAutoFix,
                        Comparisons =
                        [
                            new PropertyComparison
                            {
                                PropertyName = "ぶら下げ/タブ位置",
                                CurrentEffectiveValue = $"Left={st.LeftTwips}, Hanging={st.HangingTwips}, Tab={tabPos?.ToString() ?? "未設定"}",
                                ExpectedOrFixedValue = $"Left={expectedLeft}, Hanging={expectedHanging}, Tab={expectedLeft}"
                            }
                        ],
                        Fix = new FixDescriptor
                        {
                            Kind = FixKind.AlignHangingIndent,
                            IntParam1 = expectedLeft,
                            IntParam2 = expectedHanging
                        }
                    });
                }
            }

            // IND-04: Unwanted positive right indent
            if (!skipBodyIndent && profile.Rules.IndentNormalization.RemoveRightIndentEnabled &&
                st.RightTwips > profile.Rules.IndentNormalization.MaxUnexpectedRightTwips &&
                st.StyleRightTwips == 0)
            {
                diagnostics.Add(new DiagnosticItem
                {
                    FilePath = filePath,
                    ParagraphIndex = pNum,
                    PartLocation = partLoc,
                    RuleId = "IND-04",
                    RuleName = "不要な右インデント除去",
                    Severity = DiagnosticSeverity.Warning,
                    Message = $"不要な右インデント ({st.RightTwips} twips) が設定されています",
                    ExcerptText = excerpt,
                    CanAutoFix = true,
                    IsSelected = profile.Rules.IndentNormalization.RemoveRightIndentAutoFix,
                    Comparisons =
                    [
                        new PropertyComparison
                        {
                            PropertyName = "右インデント",
                            CurrentEffectiveValue = $"{st.RightTwips} twips",
                            ExpectedOrFixedValue = "0 twips"
                        }
                    ],
                    Fix = new FixDescriptor { Kind = FixKind.RemoveRightIndent }
                });
            }

            // STY-01: Direct formatting override vs StyleRule
            if (!skipBodyIndent && styleRuleLookup.TryGetValue(st.CanonicalStyleKey, out var ruleEntry))
            {
                bool indentDeviates = !ruleEntry.AllowDirectIndentOverride && st.HasDirectIndentOverride &&
                                      (Math.Abs(st.LeftTwips - st.StyleLeftTwips) > ruleEntry.ToleranceTwips ||
                                       Math.Abs(st.FirstLineTwips - st.StyleFirstLineTwips) > ruleEntry.ToleranceTwips ||
                                       Math.Abs(st.RightTwips - st.StyleRightTwips) > ruleEntry.ToleranceTwips);

                bool spacingDeviates = !ruleEntry.AllowDirectSpacingOverride && st.HasDirectSpacingOverride;
                bool fontDeviates = !ruleEntry.AllowDirectFontOverride && st.HasDirectFontOverride;

                if (indentDeviates || spacingDeviates || fontDeviates)
                {
                    var reasons = new List<string>();
                    if (indentDeviates) reasons.Add("インデント");
                    if (spacingDeviates) reasons.Add("段落間隔");
                    if (fontDeviates) reasons.Add("フォント");

                    diagnostics.Add(new DiagnosticItem
                    {
                        FilePath = filePath,
                        ParagraphIndex = pNum,
                        PartLocation = partLoc,
                        RuleId = "STY-01",
                        RuleName = "直接書式の逸脱（上書き）",
                        Severity = DiagnosticSeverity.Error,
                        Message = $"{st.StyleId} スタイルに対して直接書式（{string.Join("・", reasons)}）が上書きされています",
                        ExcerptText = excerpt,
                        CanAutoFix = true,
                        IsSelected = true,
                        Comparisons =
                        [
                            new PropertyComparison
                            {
                                PropertyName = "直接書式上書き",
                                CurrentEffectiveValue = string.Join(", ", reasons),
                                ExpectedOrFixedValue = $"スタイル定義 ({st.StyleId}) へ戻す"
                            }
                        ],
                        Fix = new FixDescriptor
                        {
                            Kind = FixKind.StripDirectFormattingOverride,
                            BoolParam1 = !ruleEntry.AllowDirectFontOverride
                        }
                    });
                }
            }

            // STY-02: Pseudo-headings (Normal style + Bold/Large font or numbered heading pattern)
            if (profile.Rules.StyleCleanup.DetectPseudoHeadings &&
                !st.HeadingLevel.HasValue &&
                st.CanonicalStyleKey.Equals("Normal", StringComparison.OrdinalIgnoreCase) &&
                !prot.HasDrawing &&
                plainText.Trim().Length is >= 2 and <= 60 &&
                !plainText.TrimEnd().EndsWith('。'))
            {
                bool looksLikeHeadingFont = st.IsBold && st.FontSizePt >= profile.Rules.StyleCleanup.MinHeadingFontSizePt;
                bool looksLikeNumberedHeading = PseudoHeadingNumberRegex.IsMatch(plainText);

                if (looksLikeHeadingFont || (looksLikeNumberedHeading && st.IsBold))
                {
                    int suggestedLevel = GuessHeadingLevel(plainText, st.FontSizePt);
                    string targetStyleId = styleResolver.ResolveTargetStyleId($"Heading{suggestedLevel}");

                    diagnostics.Add(new DiagnosticItem
                    {
                        FilePath = filePath,
                        ParagraphIndex = pNum,
                        PartLocation = partLoc,
                        RuleId = "STY-02",
                        RuleName = "擬似見出しの検出",
                        Severity = DiagnosticSeverity.Warning,
                        Message = $"「標準」スタイルのまま見出し風の書式になっています（推奨: {targetStyleId}）",
                        ExcerptText = excerpt,
                        CanAutoFix = true,
                        IsSelected = profile.Rules.StyleCleanup.AutoFixPseudoHeadings,
                        Comparisons =
                        [
                            new PropertyComparison
                            {
                                PropertyName = "段落スタイル",
                                CurrentEffectiveValue = $"{st.StyleId} (Bold={st.IsBold}, {st.FontSizePt}pt)",
                                ExpectedOrFixedValue = targetStyleId
                            }
                        ],
                        Fix = new FixDescriptor
                        {
                            Kind = FixKind.AssignHeadingStyle,
                            TargetStyleId = targetStyleId
                        }
                    });
                }
            }

            // STR-01: Heading level skip
            if (st.HeadingLevel is int hLevel)
            {
                if (profile.Rules.Structure.DetectHeadingLevelSkip &&
                    prevHeadingLevel.HasValue &&
                    hLevel > prevHeadingLevel.Value + 1)
                {
                    int fixedLevel = prevHeadingLevel.Value + 1;
                    string targetStyleId = styleResolver.ResolveTargetStyleId($"Heading{fixedLevel}");

                    diagnostics.Add(new DiagnosticItem
                    {
                        FilePath = filePath,
                        ParagraphIndex = pNum,
                        PartLocation = partLoc,
                        RuleId = "STR-01",
                        RuleName = "見出し階層の飛躍",
                        Severity = DiagnosticSeverity.Warning,
                        Message = $"見出し{prevHeadingLevel.Value} の直後に 見出し{hLevel} が来ています（階層スキップ）",
                        ExcerptText = excerpt,
                        CanAutoFix = true,
                        IsSelected = profile.Rules.Structure.AutoFixHeadingLevelSkip,
                        Comparisons =
                        [
                            new PropertyComparison
                            {
                                PropertyName = "見出し階層",
                                CurrentEffectiveValue = $"Heading{hLevel}",
                                ExpectedOrFixedValue = $"Heading{fixedLevel} ({targetStyleId})"
                            }
                        ],
                        Fix = new FixDescriptor
                        {
                            Kind = FixKind.AdjustHeadingLevel,
                            TargetStyleId = targetStyleId
                        }
                    });
                }
                prevHeadingLevel = hLevel;

                // STR-02: Mixed manual heading number + auto numbering
                if (profile.Rules.Structure.DetectMixedHeadingNumbers &&
                    st.IsNumberedList &&
                    ManualHeadingPrefixRegex.IsMatch(plainText))
                {
                    var cleaned = ManualHeadingPrefixRegex.Replace(plainText, "", 1);
                    diagnostics.Add(new DiagnosticItem
                    {
                        FilePath = filePath,
                        ParagraphIndex = pNum,
                        PartLocation = partLoc,
                        RuleId = "STR-02",
                        RuleName = "手打ち章番号と自動番号の混在",
                        Severity = DiagnosticSeverity.Error,
                        Message = "自動番号付きの見出しに手打ちの章番号が重複入力されています",
                        ExcerptText = excerpt,
                        CanAutoFix = true,
                        IsSelected = profile.Rules.Structure.AutoFixMixedHeadingNumbers,
                        Comparisons =
                        [
                            new PropertyComparison
                            {
                                PropertyName = "見出しテキスト",
                                CurrentEffectiveValue = excerpt,
                                ExpectedOrFixedValue = cleaned.Trim()
                            }
                        ],
                        Fix = new FixDescriptor { Kind = FixKind.RemoveDuplicateManualHeadingNumber }
                    });
                }
            }

            // STR-03: Bullet list numId fragmentation
            if (profile.Rules.Structure.UnifyBulletLists && st.IsBulletList && st.NumId is int bNumId)
            {
                observedBulletNumIds.Add(bNumId);
                int targetNumId = primaryBulletNumId ?? bNumId;
                int expectedLeft = profile.Rules.Structure.BulletBaseIndentTwips * ((st.Ilvl ?? 0) + 1);
                int expectedHanging = profile.Rules.Structure.BulletHangingTwips;

                if (bNumId != targetNumId || Math.Abs(st.LeftTwips - expectedLeft) > 40)
                {
                    diagnostics.Add(new DiagnosticItem
                    {
                        FilePath = filePath,
                        ParagraphIndex = pNum,
                        PartLocation = partLoc,
                        RuleId = "STR-03",
                        RuleName = "箇条書きレベルの不整合",
                        Severity = DiagnosticSeverity.Warning,
                        Message = $"箇条書きのリスト定義 (numId={bNumId}) またはインデントが標準と不整合です",
                        ExcerptText = excerpt,
                        CanAutoFix = true,
                        IsSelected = profile.Rules.Structure.AutoFixBulletLists,
                        Comparisons =
                        [
                            new PropertyComparison
                            {
                                PropertyName = "リスト定義 / インデント",
                                CurrentEffectiveValue = $"numId={bNumId}, Left={st.LeftTwips}",
                                ExpectedOrFixedValue = $"numId={targetNumId}, Left={expectedLeft}, Hanging={expectedHanging}"
                            }
                        ],
                        Fix = new FixDescriptor
                        {
                            Kind = FixKind.UnifyBulletList,
                            IntParam1 = targetNumId,
                            IntParam2 = expectedLeft,
                            IntParam3 = expectedHanging
                        }
                    });
                }
            }

            // PAR-02: Soft line break (<w:br/>) misuse
            if (profile.Rules.ParagraphCleanup.DetectSoftLineBreakMisuse && !prot.HasDrawing)
            {
                int softBrCount = p.Descendants<Break>().Count(b => b.Type is null || b.Type.Value == BreakValues.TextWrapping);
                if (softBrCount >= profile.Rules.ParagraphCleanup.MinSoftBreaksToFlag)
                {
                    diagnostics.Add(new DiagnosticItem
                    {
                        FilePath = filePath,
                        ParagraphIndex = pNum,
                        PartLocation = partLoc,
                        RuleId = "PAR-02",
                        RuleName = "強制改行 (Shift+Enter) の誤用",
                        Severity = DiagnosticSeverity.Warning,
                        Message = $"段落内に強制改行 (<w:br/>) が {softBrCount} 箇所含まれています",
                        ExcerptText = excerpt,
                        CanAutoFix = true,
                        IsSelected = profile.Rules.ParagraphCleanup.AutoFixSoftLineBreaks,
                        Comparisons =
                        [
                            new PropertyComparison
                            {
                                PropertyName = "段落区切り",
                                CurrentEffectiveValue = $"強制改行 {softBrCount} 箇所",
                                ExpectedOrFixedValue = $"{softBrCount + 1} 個の通常段落 (<w:p>) へ分割"
                            }
                        ],
                        Fix = new FixDescriptor { Kind = FixKind.SplitSoftLineBreaks }
                    });
                }
            }
        }
    }

    private static void EvaluateHeaderFooterRules(
        MainDocumentPart mainPart,
        StyleHierarchyResolver styleResolver,
        LinterProfile profile,
        string filePath,
        List<DiagnosticItem> diagnostics)
    {
        var hfParagraphs = new List<(Paragraph Para, string Loc)>();
        foreach (var hp in mainPart.HeaderParts)
        {
            if (hp.Header is null) continue;
            foreach (var p in hp.Header.Descendants<Paragraph>())
                hfParagraphs.Add((p, "Header"));
        }
        foreach (var fp in mainPart.FooterParts)
        {
            if (fp.Footer is null) continue;
            foreach (var p in fp.Footer.Descendants<Paragraph>())
                hfParagraphs.Add((p, "Footer"));
        }

        int idx = 0;
        foreach (var (p, loc) in hfParagraphs)
        {
            idx++;
            if (OpenXmlHelpers.IsEmptyParagraph(p)) continue;
            var (hasPseudo, desc, _) = DetectPseudoIndent(p, profile.Rules.PseudoIndent);
            if (hasPseudo && profile.Rules.PseudoIndent.Enabled)
            {
                diagnostics.Add(new DiagnosticItem
                {
                    FilePath = filePath,
                    ParagraphIndex = idx,
                    PartLocation = loc,
                    RuleId = "IND-01",
                    RuleName = "擬似インデント検出・変換",
                    Severity = DiagnosticSeverity.Warning,
                    Message = $"{loc} 内の行頭に手動字下げ（{desc}）があります",
                    ExcerptText = OpenXmlHelpers.GetTruncatedExcerpt(p),
                    CanAutoFix = false,
                    IsSelected = false
                });
            }
        }
    }

    private static void EmitFigureDiagnostics(
        CaptionAndCrossRefResolution figRes,
        LinterProfile profile,
        string filePath,
        List<DiagnosticItem> diagnostics)
    {
        var cfg = profile.Rules.Figures;
        if (!cfg.Enabled) return;

        foreach (var fig in figRes.Figures)
        {
            var e = fig.Entry;
            if (!e.HasCaption)
            {
                diagnostics.Add(new DiagnosticItem
                {
                    FilePath = filePath,
                    ParagraphIndex = e.FigureParagraphIndex,
                    PartLocation = "Body",
                    RuleId = "FIG-01",
                    RuleName = "図番の欠落検出・自動追加",
                    Severity = DiagnosticSeverity.Error,
                    Message = $"図番キャプションがありません（自動追加候補: {e.NewLabel}）",
                    ExcerptText = "[画像/図形]",
                    CanAutoFix = true,
                    IsSelected = cfg.AutoAddMissingCaption,
                    Comparisons =
                    [
                        new PropertyComparison
                        {
                            PropertyName = "図番キャプション",
                            CurrentEffectiveValue = "なし",
                            ExpectedOrFixedValue = $"{e.NewLabel} {e.CaptionTitle} (SEQフィールド + {e.BookmarkName})"
                        }
                    ],
                    Fix = new FixDescriptor
                    {
                        Kind = FixKind.InsertMissingFigureCaption,
                        StringParam1 = e.NewLabel,
                        StringParam2 = e.BookmarkName,
                        StringParam3 = e.CaptionTitle
                    }
                });
            }
            else if (e.IsManualCaption)
            {
                diagnostics.Add(new DiagnosticItem
                {
                    FilePath = filePath,
                    ParagraphIndex = e.CaptionParagraphIndex ?? e.FigureParagraphIndex,
                    PartLocation = "Body",
                    RuleId = "FIG-02",
                    RuleName = "手打ち図番のフィールド化・連番正規化",
                    Severity = DiagnosticSeverity.Warning,
                    Message = $"手打ち図番 '{e.OldLabel}' を正式なSEQフィールド '{e.NewLabel}' へ正規化します",
                    ExcerptText = $"{e.OldLabel} {e.CaptionTitle}",
                    CanAutoFix = true,
                    IsSelected = cfg.ConvertManualCaptionToField,
                    Comparisons =
                    [
                        new PropertyComparison
                        {
                            PropertyName = "図番形式",
                            CurrentEffectiveValue = $"手打ち ({e.OldLabel})",
                            ExpectedOrFixedValue = $"SEQフィールド ({e.NewLabel}) + {e.BookmarkName}"
                        }
                    ],
                    Fix = new FixDescriptor
                    {
                        Kind = FixKind.ConvertManualCaptionToField,
                        StringParam1 = e.NewLabel,
                        StringParam2 = e.BookmarkName,
                        StringParam3 = e.CaptionTitle
                    }
                });
            }

            if (cfg.AlignAndKeepTogether && (fig.NeedsAlignmentFix || fig.NeedsKeepNextFix))
            {
                diagnostics.Add(new DiagnosticItem
                {
                    FilePath = filePath,
                    ParagraphIndex = e.FigureParagraphIndex,
                    PartLocation = "Body",
                    RuleId = "FIG-04",
                    RuleName = "図と図番の配置・分離防止",
                    Severity = DiagnosticSeverity.Warning,
                    Message = $"図({e.NewLabel})とキャプションの配置({cfg.Alignment})または分離防止(keepNext)が不整合です",
                    ExcerptText = $"[図] {e.NewLabel}",
                    CanAutoFix = true,
                    IsSelected = cfg.AutoFixAlignAndKeepTogether,
                    Comparisons =
                    [
                        new PropertyComparison
                        {
                            PropertyName = "配置 / 分離防止",
                            CurrentEffectiveValue = $"Alignment={fig.FigureStyle.Justification}, KeepNext={fig.FigureStyle.KeepNext}",
                            ExpectedOrFixedValue = $"Alignment={cfg.Alignment}, KeepNext={cfg.RequireKeepWithNext}"
                        }
                    ],
                    Fix = new FixDescriptor
                    {
                        Kind = FixKind.AlignAndKeepFigureWithCaption,
                        IntParam1 = e.CaptionParagraphIndex ?? 0,
                        StringParam1 = cfg.Alignment,
                        BoolParam1 = cfg.RequireKeepWithNext
                    }
                });
            }
        }

        foreach (var cref in figRes.CrossRefIssues)
        {
            if (cref.IsBroken)
            {
                if (!cfg.DetectBrokenAndUnreferenced) continue;
                diagnostics.Add(new DiagnosticItem
                {
                    FilePath = filePath,
                    ParagraphIndex = cref.ParagraphIndex,
                    PartLocation = "Body",
                    RuleId = "FIG-05",
                    RuleName = "リンク切れ・未参照図の検出",
                    Severity = DiagnosticSeverity.Error,
                    Message = $"存在しない図番またはリンク切れの参照 ('{cref.MatchedText}') があります",
                    ExcerptText = cref.ExcerptText,
                    CanAutoFix = false,
                    IsSelected = false,
                    Comparisons =
                    [
                        new PropertyComparison
                        {
                            PropertyName = "相互参照",
                            CurrentEffectiveValue = cref.MatchedText,
                            ExpectedOrFixedValue = "手動確認が必要（参照先が存在しません）"
                        }
                    ]
                });
            }
            else if (cref.TargetFigure is not null)
            {
                diagnostics.Add(new DiagnosticItem
                {
                    FilePath = filePath,
                    ParagraphIndex = cref.ParagraphIndex,
                    PartLocation = "Body",
                    RuleId = "FIG-03",
                    RuleName = "図番参照（相互参照）の自動更新・リンク化",
                    Severity = DiagnosticSeverity.Warning,
                    Message = cref.IsExistingField
                        ? $"相互参照の表示キャッシュが古い値です ('{cref.MatchedText}' → '{cref.ExpectedDisplayText}')"
                        : $"手打ちの図参照 '{cref.MatchedText}' をREFフィールド '{cref.ExpectedDisplayText}' へ置換します",
                    ExcerptText = cref.ExcerptText,
                    CanAutoFix = true,
                    IsSelected = cfg.AutoUpdateCrossReferences,
                    Comparisons =
                    [
                        new PropertyComparison
                        {
                            PropertyName = "参照形式",
                            CurrentEffectiveValue = cref.IsExistingField ? "REFフィールド (旧キャッシュ)" : "手打ちテキスト",
                            ExpectedOrFixedValue = "REFフィールド"
                        },
                        new PropertyComparison
                        {
                            PropertyName = "参照先",
                            CurrentEffectiveValue = cref.MatchedText,
                            ExpectedOrFixedValue = $"{cref.ExpectedDisplayText} ({cref.TargetFigure.BookmarkName})"
                        }
                    ],
                    Fix = new FixDescriptor
                    {
                        Kind = FixKind.UpdateOrLinkCrossReference,
                        StringParam1 = cref.MatchedText,
                        StringParam2 = cref.TargetFigure.BookmarkName,
                        StringParam3 = cref.ExpectedDisplayText,
                        BoolParam1 = cref.IsExistingField
                    }
                });
            }
        }

        if (cfg.DetectBrokenAndUnreferenced)
        {
            foreach (var unref in figRes.UnreferencedFigures)
            {
                diagnostics.Add(new DiagnosticItem
                {
                    FilePath = filePath,
                    ParagraphIndex = unref.FigureParagraphIndex,
                    PartLocation = "Body",
                    RuleId = "FIG-05",
                    RuleName = "リンク切れ・未参照図の検出",
                    Severity = DiagnosticSeverity.Info,
                    Message = $"図 '{unref.NewLabel}' は本文から一度も参照されていません",
                    ExcerptText = $"{unref.NewLabel} {unref.CaptionTitle}",
                    CanAutoFix = false,
                    IsSelected = false,
                    Comparisons =
                    [
                        new PropertyComparison
                        {
                            PropertyName = "本文からの参照数",
                            CurrentEffectiveValue = "0 件",
                            ExpectedOrFixedValue = "本文での言及・参照を確認"
                        }
                    ]
                });
            }
        }
    }

    private static (bool HasPseudo, string Description, int CharCount) DetectPseudoIndent(
        Paragraph p,
        PseudoIndentRuleConfig cfg)
    {
        var firstRun = p.Elements<Run>().FirstOrDefault(r =>
            r.Elements<Text>().Any(t => !string.IsNullOrEmpty(t.Text)) ||
            r.Elements<TabChar>().Any());

        if (firstRun is null) return (false, "", 0);

        // Leading <w:tab/>
        if (cfg.DetectLeadingTabs && firstRun.Elements<TabChar>().Any() &&
            !firstRun.Elements<Text>().Any(t => !string.IsNullOrEmpty(t.Text)))
        {
            return (true, "行頭タブ文字", 1);
        }

        var firstText = firstRun.Elements<Text>().FirstOrDefault(t => !string.IsNullOrEmpty(t.Text))?.Text;
        if (string.IsNullOrEmpty(firstText)) return (false, "", 0);

        if (cfg.DetectLeadingTabs && firstText[0] == '\t')
        {
            return (true, "行頭タブ文字", 1);
        }

        if (cfg.DetectFullWidthSpace && firstText[0] == '　')
        {
            int count = 0;
            while (count < firstText.Length && firstText[count] == '　') count++;
            return (true, $"行頭全角スペース{count}個", count);
        }

        if (cfg.DetectHalfWidthSpace && firstText[0] == ' ')
        {
            int count = 0;
            while (count < firstText.Length && firstText[count] == ' ') count++;
            if (count >= cfg.MinHalfWidthSpaces)
            {
                return (true, $"行頭半角スペース{count}個", count);
            }
        }

        return (false, "", 0);
    }

    private static int GuessHeadingLevel(string text, double fontSizePt)
    {
        var trimmed = text.Trim();
        if (Regex.IsMatch(trimmed, @"^[0-9０-９]+\.[0-9０-９]+\.[0-9０-９]+")) return 3;
        if (Regex.IsMatch(trimmed, @"^[0-9０-９]+\.[0-9０-９]+")) return 2;
        if (trimmed.StartsWith("第", StringComparison.Ordinal) || fontSizePt >= 15.0) return 1;
        return fontSizePt >= 13.0 ? 2 : 1;
    }

    private static void BuildOutlineTree(
        IReadOnlyList<Paragraph> bodyParagraphs,
        IReadOnlyList<EffectiveParagraphStyle> bodyStyles,
        CaptionAndCrossRefResolution figRes,
        AnalysisResult result)
    {
        var violationCountByPara = result.Diagnostics
            .Where(d => d.PartLocation == "Body" && d.ParagraphIndex > 0)
            .GroupBy(d => d.ParagraphIndex)
            .ToDictionary(g => g.Key, g => g.Count());

        var figByPara = figRes.Figures.ToDictionary(f => f.Entry.FigureParagraphIndex, f => f.Entry);

        var root = new DocumentOutlineNode
        {
            Title = Path.GetFileName(result.FilePath),
            Kind = OutlineNodeKind.Document,
            HeadingLevel = 0,
            ParagraphIndex = 0,
            ViolationCount = result.Diagnostics.Count(d => d.PartLocation == "Style")
        };

        var stack = new Stack<DocumentOutlineNode>();
        stack.Push(root);

        for (int i = 0; i < bodyParagraphs.Count; i++)
        {
            int pNum = i + 1;
            var st = bodyStyles[i];
            int pViolations = violationCountByPara.GetValueOrDefault(pNum, 0);

            if (st.HeadingLevel is int hl)
            {
                var hText = OpenXmlHelpers.GetTruncatedExcerpt(bodyParagraphs[i], 40);
                if (string.IsNullOrWhiteSpace(hText)) hText = $"見出し{hl} (#{pNum})";

                while (stack.Count > 1 && stack.Peek().HeadingLevel >= hl)
                {
                    stack.Pop();
                }

                var node = new DocumentOutlineNode
                {
                    Title = hText,
                    Kind = OutlineNodeKind.Heading,
                    HeadingLevel = hl,
                    ParagraphIndex = pNum,
                    ViolationCount = pViolations
                };
                stack.Peek().Children.Add(node);
                stack.Push(node);
            }
            else if (figByPara.TryGetValue(pNum, out var figEntry))
            {
                int capViol = figEntry.CaptionParagraphIndex.HasValue
                    ? violationCountByPara.GetValueOrDefault(figEntry.CaptionParagraphIndex.Value, 0)
                    : 0;

                var figNode = new DocumentOutlineNode
                {
                    Title = $"[図] {figEntry.NewLabel} {(figEntry.CaptionTitle == "[タイトルを入力]" ? "" : figEntry.CaptionTitle)}".Trim(),
                    Kind = OutlineNodeKind.Figure,
                    HeadingLevel = 99,
                    ParagraphIndex = pNum,
                    ViolationCount = pViolations + capViol
                };
                stack.Peek().Children.Add(figNode);
            }
            else if (pViolations > 0)
            {
                stack.Peek().ViolationCount += pViolations;
            }
        }

        result.OutlineNodes.Add(root);
    }
}
