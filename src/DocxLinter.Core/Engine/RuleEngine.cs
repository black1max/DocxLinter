using System.Diagnostics;
using System.Globalization;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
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

        // Single-pass indexing of body paragraphs (excluding mc:Fallback ghost paragraphs)
        var bodyParagraphs = body.Descendants<Paragraph>()
            .Where(p => !p.Ancestors<AlternateContentFallback>().Any())
            .ToList();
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

        // 1b. Section page metrics & Floating / Front / Behind-Text figure layout zone analysis
        var pageMetrics = OpenXmlHelpers.ResolveSectionPageMetrics(mainPart);
        var floatingZones = OpenXmlHelpers.AnalyzeFloatingZones(
            bodyParagraphs, bodyStyles, bodyProtections, profile.Rules.Figures, pageMetrics);

        // 2. Figure & Cross-Ref resolution (FIG-01..FIG-07)
        var figResolution = new CaptionAndCrossRefResolver().Resolve(
            bodyParagraphs, bodyStyles, bodyProtections, profile.Rules.Figures, numbering, floatingZones);
        result.TotalFigures = figResolution.Figures.Count;
        result.FigureMappings.AddRange(figResolution.Figures.Select(f => f.Entry));
        EmitFigureDiagnostics(figResolution, profile, filePath, result.Diagnostics);

        // 2b. Table & Cross-Ref resolution (TBL-01..TBL-05)
        var tblResolution = new TableAndCrossRefResolver().Resolve(
            body, bodyParagraphs, bodyStyles, bodyProtections, profile.Rules.Tables, numbering);
        result.TotalTables = tblResolution.Tables.Count;
        result.TableMappings.AddRange(tblResolution.Tables.Select(t => t.Entry));
        EmitTableDiagnostics(tblResolution, profile, filePath, result.Diagnostics);

        // 3. Paragraph-by-paragraph rules (IND-*, STY-01/02, STR-*, PAR-01/02/03, TXT-01..03, PRS-01..06)
        EvaluateParagraphRules(
            bodyParagraphs, bodyStyles, bodyProtections, floatingZones,
            styleResolver, numbering, profile, filePath, result.Diagnostics);

        // 3b. Security / Metadata / Hidden info inspection (SEC-01..SEC-04)
        EvaluateSecurityRules(doc, mainPart, bodyParagraphs, profile, filePath, result.Diagnostics);

        // 4. Optional Header / Footer scan if enabled
        if (!profile.Options.IgnoreHeadersAndFooters)
        {
            EvaluateHeaderFooterRules(mainPart, styleResolver, profile, filePath, result.Diagnostics);
        }

        // 5. Build Document Outline Tree (Chapters/Headings + Figures + Tables + Violation counts)
        BuildOutlineTree(bodyParagraphs, bodyStyles, figResolution, tblResolution, result);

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

        // STY-04: Sync with template styles (including missing styles, fonts, sizes, bold, color, spacing, alignment)
        if (profile.Rules.StyleCleanup.SyncWithTemplateStyles && profile.TemplateStyles.Count > 0)
        {
            foreach (var tpl in profile.TemplateStyles)
            {
                var targetId = styleResolver.ResolveTargetStyleId(tpl.CanonicalKey ?? tpl.StyleId);
                if (!styleResolver.StylesById.ContainsKey(targetId))
                {
                    if (tpl.CreateIfMissing)
                    {
                        diagnostics.Add(new DiagnosticItem
                        {
                            FilePath = filePath,
                            ParagraphIndex = 0,
                            PartLocation = "Style",
                            RuleId = "STY-04",
                            RuleName = "スタイル定義の同期",
                            Severity = DiagnosticSeverity.Warning,
                            Message = $"基準テンプレートのスタイル '{targetId}' が文書内に存在しないため新規追加します",
                            ExcerptText = $"StyleId={targetId}",
                            CanAutoFix = true,
                            IsSelected = profile.Rules.StyleCleanup.AutoFixTemplateSync,
                            Comparisons =
                            [
                                new PropertyComparison
                                {
                                    PropertyName = $"スタイル({targetId})",
                                    CurrentEffectiveValue = "未定義",
                                    ExpectedOrFixedValue = $"新規作成 (Font={tpl.EastAsiaFontName ?? tpl.FontName ?? "既定"}, {tpl.FontSizePt ?? 10.5}pt)"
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
                    continue;
                }

                var current = styleResolver.ResolveStyleOnly(targetId);
                var diffs = new List<PropertyComparison>();

                if (tpl.FirstLineChars.HasValue && current.StyleFirstLineChars != tpl.FirstLineChars)
                    diffs.Add(new PropertyComparison { PropertyName = "字下げ(FirstLineChars)", CurrentEffectiveValue = (current.StyleFirstLineChars ?? 0).ToString(), ExpectedOrFixedValue = tpl.FirstLineChars.Value.ToString() });
                if (tpl.LeftChars.HasValue && current.StyleLeftChars != tpl.LeftChars)
                    diffs.Add(new PropertyComparison { PropertyName = "左インデント(LeftChars)", CurrentEffectiveValue = (current.StyleLeftChars ?? 0).ToString(), ExpectedOrFixedValue = tpl.LeftChars.Value.ToString() });
                if (tpl.KeepNext.HasValue && current.StyleKeepNext != tpl.KeepNext.Value)
                    diffs.Add(new PropertyComparison { PropertyName = "分離禁止(KeepNext)", CurrentEffectiveValue = current.StyleKeepNext.ToString(), ExpectedOrFixedValue = tpl.KeepNext.Value.ToString() });
                if (tpl.SpacingBeforeTwips.HasValue && current.StyleSpacingBeforeTwips != tpl.SpacingBeforeTwips)
                    diffs.Add(new PropertyComparison { PropertyName = "段落前間隔", CurrentEffectiveValue = (current.StyleSpacingBeforeTwips ?? 0).ToString(), ExpectedOrFixedValue = tpl.SpacingBeforeTwips.Value.ToString() });
                if (tpl.SpacingAfterTwips.HasValue && current.StyleSpacingAfterTwips != tpl.SpacingAfterTwips)
                    diffs.Add(new PropertyComparison { PropertyName = "段落後間隔", CurrentEffectiveValue = (current.StyleSpacingAfterTwips ?? 0).ToString(), ExpectedOrFixedValue = tpl.SpacingAfterTwips.Value.ToString() });
                if (!string.IsNullOrEmpty(tpl.Justification) && !string.Equals(current.Justification, tpl.Justification, StringComparison.OrdinalIgnoreCase))
                    diffs.Add(new PropertyComparison { PropertyName = "配置", CurrentEffectiveValue = current.Justification, ExpectedOrFixedValue = tpl.Justification });
                if (tpl.FontSizePt.HasValue && Math.Abs(current.StyleFontSizePt - tpl.FontSizePt.Value) > 0.1)
                    diffs.Add(new PropertyComparison { PropertyName = "フォントサイズ", CurrentEffectiveValue = $"{current.StyleFontSizePt:0.#}pt", ExpectedOrFixedValue = $"{tpl.FontSizePt.Value:0.#}pt" });
                if (tpl.IsBold.HasValue && current.StyleIsBold != tpl.IsBold.Value)
                    diffs.Add(new PropertyComparison { PropertyName = "太字(Bold)", CurrentEffectiveValue = current.StyleIsBold.ToString(), ExpectedOrFixedValue = tpl.IsBold.Value.ToString() });
                var tplEa = tpl.EastAsiaFontName ?? tpl.FontName;
                if (!string.IsNullOrEmpty(tplEa) && !string.Equals(current.StyleEastAsiaFontName ?? current.StyleFontName, tplEa, StringComparison.OrdinalIgnoreCase))
                    diffs.Add(new PropertyComparison { PropertyName = "日本語フォント", CurrentEffectiveValue = current.StyleEastAsiaFontName ?? current.StyleFontName ?? "(既定)", ExpectedOrFixedValue = tplEa });
                if (!string.IsNullOrEmpty(tpl.AsciiFontName) && !string.Equals(current.StyleAsciiFontName, tpl.AsciiFontName, StringComparison.OrdinalIgnoreCase))
                    diffs.Add(new PropertyComparison { PropertyName = "英数字フォント", CurrentEffectiveValue = current.StyleAsciiFontName ?? "(既定)", ExpectedOrFixedValue = tpl.AsciiFontName });
                if (!string.IsNullOrEmpty(tpl.ColorHex) && !string.Equals(current.StyleColorHex, tpl.ColorHex, StringComparison.OrdinalIgnoreCase))
                    diffs.Add(new PropertyComparison { PropertyName = "文字色", CurrentEffectiveValue = current.StyleColorHex ?? "(自動)", ExpectedOrFixedValue = tpl.ColorHex });

                if (diffs.Count > 0)
                {
                    diagnostics.Add(new DiagnosticItem
                    {
                        FilePath = filePath,
                        ParagraphIndex = 0,
                        PartLocation = "Style",
                        RuleId = "STY-04",
                        RuleName = "スタイル定義の同期",
                        Severity = DiagnosticSeverity.Warning,
                        Message = $"スタイル '{targetId}' の定義（{string.Join("・", diffs.Select(d => d.PropertyName).Take(3))}）が基準テンプレートと異なります",
                        ExcerptText = $"StyleId={targetId}",
                        CanAutoFix = true,
                        IsSelected = profile.Rules.StyleCleanup.AutoFixTemplateSync,
                        Comparisons = diffs,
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

        // PAR-03: KeepNext on used Heading styles (Heading1..Heading6)
        if (profile.Rules.ParagraphCleanup.RequireHeadingKeepNext)
        {
            for (int lvl = 1; lvl <= 6; lvl++)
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
        FloatingLayoutZones floatingZones,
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
        int? activeHeadingLevel = null;
        int consecutiveEmpty = 0;

        bool needOutsideTexts = profile.Rules.TextNormalization.Enabled || profile.Rules.Prose.Enabled;
        string?[]? outsideTexts = needOutsideTexts ? new string?[paragraphs.Count] : null;
        if (outsideTexts is not null)
        {
            for (int i = 0; i < paragraphs.Count; i++)
            {
                var prot = protections[i];
                if (prot.IsInsideTable && profile.Options.IgnoreTables) continue;
                if (prot.IsInsideTextBox && profile.Options.IgnoreTextBoxes) continue;
                if (prot.IsProtectedFromAutoFix || prot.HasDrawing) continue;
                if (OpenXmlHelpers.IsEmptyParagraph(paragraphs[i])) continue;
                outsideTexts[i] = GetPlainTextOutsideFieldsForTextRules(paragraphs[i]);
            }
        }

        ProseDocumentContext? proseCtx = profile.Rules.Prose.Enabled
            ? JapaneseProseAnalyzer.AnalyzeDocumentContext(paragraphs, styles, protections, outsideTexts!, profile)
            : null;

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
            bool inNoWrapZone = i < floatingZones.IsInFloatingNoWrapZone.Length && floatingZones.IsInFloatingNoWrapZone[i];

            // PAR-01: Empty paragraphs (preserve spacer empty paragraphs inside behind-text / no-wrap figure zones)
            if (isEmpty)
            {
                if (inNoWrapZone)
                {
                    consecutiveEmpty = 0;
                    continue;
                }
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
            if (!skipBodyIndent && !inNoWrapZone && !prot.HasFloatingDrawing && profile.Rules.PseudoIndent.Enabled && !st.HeadingLevel.HasValue)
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
            if (!skipBodyIndent && !inNoWrapZone && profile.Rules.IndentNormalization.UnifyUnitsEnabled &&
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
            if (!skipBodyIndent && !inNoWrapZone && profile.Rules.IndentNormalization.RemoveRightIndentEnabled &&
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
                bool governedByHierarchicalBody = profile.Rules.HierarchicalBody.Enabled &&
                                                  activeHeadingLevel.HasValue &&
                                                  st.CanonicalStyleKey.Equals("Normal", StringComparison.OrdinalIgnoreCase);

                bool indentDeviates = !governedByHierarchicalBody && !inNoWrapZone &&
                                      !ruleEntry.AllowDirectIndentOverride && st.HasDirectIndentOverride &&
                                      (Math.Abs(st.LeftTwips - st.StyleLeftTwips) > ruleEntry.ToleranceTwips ||
                                       Math.Abs(st.FirstLineTwips - st.StyleFirstLineTwips) > ruleEntry.ToleranceTwips ||
                                       Math.Abs(st.RightTwips - st.StyleRightTwips) > ruleEntry.ToleranceTwips);

                bool protectInlineLineRule = prot.HasInlineDrawing &&
                                             string.Equals(st.StyleLineRule, "exact", StringComparison.OrdinalIgnoreCase) &&
                                             !string.Equals(st.LineRule, "exact", StringComparison.OrdinalIgnoreCase);

                bool spacingDeviates = !inNoWrapZone && !protectInlineLineRule && !ruleEntry.AllowDirectSpacingOverride && st.HasDirectSpacingOverride;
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

            // STY-02: Pseudo-headings (Normal style + Bold/Large font or numbered/Japanese chapter-section-subsection pattern)
            if (profile.Rules.StyleCleanup.DetectPseudoHeadings &&
                !st.HeadingLevel.HasValue &&
                st.CanonicalStyleKey.Equals("Normal", StringComparison.OrdinalIgnoreCase) &&
                !prot.HasDrawing &&
                plainText.Trim().Length is >= 2 and <= 70 &&
                !plainText.TrimEnd().EndsWith('。'))
            {
                bool looksLikeHeadingFont = st.IsBold && st.FontSizePt >= profile.Rules.StyleCleanup.MinHeadingFontSizePt;
                bool hasExplicitPattern = HeadingPatternClassifier.TryClassifyExplicitHeadingLevel(
                    plainText, profile.Rules.StyleCleanup.DetectSubItemHeadings, out int explicitLevel, out string patternLabel);
                bool looksLikeNumberedHeading = hasExplicitPattern &&
                    (st.IsBold || (profile.Rules.StyleCleanup.DetectPlainTextNumberedHeadings && !st.IsBulletList && !st.IsNumberedList));

                if (looksLikeHeadingFont || looksLikeNumberedHeading)
                {
                    int suggestedLevel = hasExplicitPattern ? explicitLevel : GuessHeadingLevel(plainText, st.FontSizePt);
                    string targetStyleId = styleResolver.ResolveTargetStyleId($"Heading{suggestedLevel}");
                    string detailReason = hasExplicitPattern ? $"見出しパターン({patternLabel})" : $"Bold={st.IsBold}, {st.FontSizePt}pt";

                    diagnostics.Add(new DiagnosticItem
                    {
                        FilePath = filePath,
                        ParagraphIndex = pNum,
                        PartLocation = partLoc,
                        RuleId = "STY-02",
                        RuleName = "擬似見出しの検出",
                        Severity = DiagnosticSeverity.Warning,
                        Message = $"「標準」スタイルのまま見出し ({detailReason}) になっています（推奨: {targetStyleId}）",
                        ExcerptText = excerpt,
                        CanAutoFix = true,
                        IsSelected = profile.Rules.StyleCleanup.AutoFixPseudoHeadings,
                        Comparisons =
                        [
                            new PropertyComparison
                            {
                                PropertyName = "段落スタイル",
                                CurrentEffectiveValue = $"{st.StyleId} ({detailReason})",
                                ExpectedOrFixedValue = targetStyleId
                            }
                        ],
                        Fix = new FixDescriptor
                        {
                            Kind = FixKind.AssignHeadingStyle,
                            TargetStyleId = targetStyleId,
                            IntParam1 = suggestedLevel
                        }
                    });

                    if (profile.Rules.StyleCleanup.AutoFixPseudoHeadings)
                    {
                        activeHeadingLevel = suggestedLevel;
                    }
                }
            }

            // STR-01 / STR-04 / STR-02: Heading hierarchy & number-style consistency
            if (st.HeadingLevel is int hLevel)
            {
                int effectiveHLevel = hLevel;

                // STR-04: Heading numbering pattern vs assigned Heading level mismatch
                if (profile.Rules.Structure.DetectHeadingNumberStyleMismatch &&
                    HeadingPatternClassifier.TryClassifyExplicitHeadingLevel(
                        plainText, profile.Rules.StyleCleanup.DetectSubItemHeadings, out int expectedHLevel, out string hPatternLabel) &&
                    expectedHLevel != hLevel)
                {
                    string targetStyleId = styleResolver.ResolveTargetStyleId($"Heading{expectedHLevel}");
                    diagnostics.Add(new DiagnosticItem
                    {
                        FilePath = filePath,
                        ParagraphIndex = pNum,
                        PartLocation = partLoc,
                        RuleId = "STR-04",
                        RuleName = "見出し番号とスタイルの階層不一致",
                        Severity = DiagnosticSeverity.Warning,
                        Message = $"見出し表記「{hPatternLabel}」に対してスタイル階層 (Heading{hLevel}) が一致していません（推奨: {targetStyleId}）",
                        ExcerptText = excerpt,
                        CanAutoFix = true,
                        IsSelected = profile.Rules.Structure.AutoFixHeadingNumberStyleMismatch,
                        Comparisons =
                        [
                            new PropertyComparison
                            {
                                PropertyName = "見出しスタイル階層",
                                CurrentEffectiveValue = $"Heading{hLevel} ({st.StyleId})",
                                ExpectedOrFixedValue = $"Heading{expectedHLevel} ({targetStyleId})"
                            }
                        ],
                        Fix = new FixDescriptor
                        {
                            Kind = FixKind.AdjustHeadingLevel,
                            TargetStyleId = targetStyleId,
                            IntParam1 = expectedHLevel
                        }
                    });

                    if (profile.Rules.Structure.AutoFixHeadingNumberStyleMismatch)
                    {
                        effectiveHLevel = expectedHLevel;
                    }
                }

                if (profile.Rules.Structure.DetectHeadingLevelSkip &&
                    prevHeadingLevel.HasValue &&
                    effectiveHLevel > prevHeadingLevel.Value + 1)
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
                        Message = $"見出し{prevHeadingLevel.Value} の直後に 見出し{effectiveHLevel} が来ています（階層スキップ）",
                        ExcerptText = excerpt,
                        CanAutoFix = true,
                        IsSelected = profile.Rules.Structure.AutoFixHeadingLevelSkip,
                        Comparisons =
                        [
                            new PropertyComparison
                            {
                                PropertyName = "見出し階層",
                                CurrentEffectiveValue = $"Heading{effectiveHLevel}",
                                ExpectedOrFixedValue = $"Heading{fixedLevel} ({targetStyleId})"
                            }
                        ],
                        Fix = new FixDescriptor
                        {
                            Kind = FixKind.AdjustHeadingLevel,
                            TargetStyleId = targetStyleId,
                            IntParam1 = fixedLevel
                        }
                    });

                    if (profile.Rules.Structure.AutoFixHeadingLevelSkip)
                    {
                        effectiveHLevel = fixedLevel;
                    }
                }
                prevHeadingLevel = effectiveHLevel;
                activeHeadingLevel = effectiveHLevel;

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

            // PAR-02: Soft line break (<w:br/>) misuse (exclude float-clearing breaks w:clear)
            if (profile.Rules.ParagraphCleanup.DetectSoftLineBreakMisuse && !prot.HasDrawing && !inNoWrapZone)
            {
                int softBrCount = p.Descendants<Break>().Count(b =>
                    (b.Type is null || b.Type.Value == BreakValues.TextWrapping) &&
                    (b.Clear is null || b.Clear.Value == BreakTextRestartLocationValues.None));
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

            // FIG-06 (small inline image <50pt in exact line-spacing paragraph)
            if (profile.Rules.Figures.Enabled &&
                profile.Rules.Figures.FixInlineExactLineSpacing &&
                prot.HasInlineDrawing &&
                !prot.IsQualifyingFigure(profile.Rules.Figures.MinImageWidthPt, profile.Rules.Figures.MinImageHeightPt) &&
                string.Equals(st.LineRule, "exact", StringComparison.OrdinalIgnoreCase) &&
                OpenXmlHelpers.PointsToTwips(prot.MaxImageHeightPt) > (st.LineSpacingTwips ?? 240))
            {
                diagnostics.Add(new DiagnosticItem
                {
                    FilePath = filePath,
                    ParagraphIndex = pNum,
                    PartLocation = partLoc,
                    RuleId = "FIG-06",
                    RuleName = "行内図の「行間：固定値」による重なり・欠け防止",
                    Severity = DiagnosticSeverity.Warning,
                    Message = $"行内画像を含む段落の行間が「固定値({st.LineSpacingTwips ?? 240} twips)」のため、画像が上の文章と重なるか上部が欠けます",
                    ExcerptText = excerpt,
                    CanAutoFix = true,
                    IsSelected = true,
                    Comparisons =
                    [
                        new PropertyComparison
                        {
                            PropertyName = "行間設定 (w:spacing)",
                            CurrentEffectiveValue = $"固定値 ({st.LineSpacingTwips ?? 240} twips)",
                            ExpectedOrFixedValue = "1行 / 自動 (lineRule=auto)"
                        }
                    ],
                    Fix = new FixDescriptor { Kind = FixKind.FixInlineFigureExactLineSpacing }
                });
            }

            // FIG-06 (non-qualifying opaque Front/Floating drawing e.g. wide strip <50pt height, or footer-overflowing drawing)
            if (profile.Rules.Figures.Enabled &&
                profile.Rules.Figures.PreventBehindTextOverlap &&
                floatingZones.ParagraphsNeedingWrapConversion.Contains(i) &&
                !prot.IsQualifyingFigure(profile.Rules.Figures.MinImageWidthPt, profile.Rules.Figures.MinImageHeightPt))
            {
                diagnostics.Add(new DiagnosticItem
                {
                    FilePath = filePath,
                    ParagraphIndex = pNum,
                    PartLocation = partLoc,
                    RuleId = "FIG-06",
                    RuleName = "前面・浮動図の本文隠れ・フッター重なり防止",
                    Severity = DiagnosticSeverity.Warning,
                    Message = "「前面」または浮動配置の図が本文を隠すか、フッター領域へはみ出す恐れがあります",
                    ExcerptText = excerpt,
                    CanAutoFix = true,
                    IsSelected = profile.Rules.Figures.AutoFixBehindTextOverlap,
                    Comparisons =
                    [
                        new PropertyComparison
                        {
                            PropertyName = "図の配置・サイズ",
                            CurrentEffectiveValue = "前面 / 浮動配置",
                            ExpectedOrFixedValue = "専用段落の行内図 (inline) / 印字領域内へ自動調整"
                        }
                    ],
                    Fix = new FixDescriptor { Kind = FixKind.ConvertFloatingFigureWrapToTopAndBottom }
                });
            }

            // IND-05: Chapter / Section / Subsection hierarchical body indentation & style
            if (profile.Rules.HierarchicalBody.Enabled &&
                !inNoWrapZone &&
                activeHeadingLevel.HasValue &&
                !st.HeadingLevel.HasValue &&
                !prot.HasDrawing &&
                !st.IsBulletList &&
                !st.IsNumberedList &&
                !st.CanonicalStyleKey.Equals("Caption", StringComparison.OrdinalIgnoreCase))
            {
                var hb = profile.Rules.HierarchicalBody;
                int clamped = Math.Clamp(activeHeadingLevel.Value, 1, Math.Max(1, hb.MaxHeadingLevelForIndent));
                int expectedLeftChars = hb.BaseLeftChars + (clamped - 1) * hb.StepLeftCharsPerLevel;
                int expectedLeftTwips = OpenXmlHelpers.CharsToTwips(expectedLeftChars, st.FontSizePt);
                int expectedFirstLineChars = hb.BodyFirstLineChars;
                int expectedFirstLineTwips = OpenXmlHelpers.CharsToTwips(expectedFirstLineChars, st.FontSizePt);
                string? targetBodyStyleId = hb.UseDedicatedBodyStyles ? $"{hb.DedicatedStyleIdPrefix}{clamped}" : null;

                bool styleMismatch = hb.UseDedicatedBodyStyles &&
                                     !string.Equals(st.StyleId, targetBodyStyleId, StringComparison.OrdinalIgnoreCase);
                bool leftMismatch = Math.Abs(st.LeftTwips - expectedLeftTwips) > 25;
                bool firstLineMismatch = expectedFirstLineChars > 0 && Math.Abs(st.FirstLineTwips - expectedFirstLineTwips) > 25;

                if (styleMismatch || leftMismatch || firstLineMismatch)
                {
                    string expectedDesc = hb.UseDedicatedBodyStyles
                        ? $"{targetBodyStyleId} (Left={expectedLeftChars / 100.0:0.#}字, FirstLine={expectedFirstLineChars / 100.0:0.#}字)"
                        : $"LeftChars={expectedLeftChars} ({expectedLeftChars / 100.0:0.#}字), FirstLineChars={expectedFirstLineChars} ({expectedFirstLineChars / 100.0:0.#}字)";

                    diagnostics.Add(new DiagnosticItem
                    {
                        FilePath = filePath,
                        ParagraphIndex = pNum,
                        PartLocation = partLoc,
                        RuleId = "IND-05",
                        RuleName = "見出し階層に応じた本文インデント・スタイル統一",
                        Severity = DiagnosticSeverity.Warning,
                        Message = $"直前の見出し階層 (レベル{activeHeadingLevel.Value}) に対して本文の左インデント・スタイルが不整合です",
                        ExcerptText = excerpt,
                        CanAutoFix = true,
                        IsSelected = hb.AutoFix,
                        Comparisons =
                        [
                            new PropertyComparison
                            {
                                PropertyName = "階層本文インデント / スタイル",
                                CurrentEffectiveValue = $"Style={st.StyleId}, Left={st.LeftTwips}twips, FirstLine={st.FirstLineTwips}twips",
                                ExpectedOrFixedValue = expectedDesc
                            }
                        ],
                        Fix = new FixDescriptor
                        {
                            Kind = FixKind.ApplyHierarchicalBodyStyleAndIndent,
                            TargetStyleId = targetBodyStyleId,
                            IntParam1 = expectedLeftChars,
                            IntParam2 = expectedFirstLineChars,
                            IntParam3 = clamped,
                            BoolParam1 = hb.UseDedicatedBodyStyles
                        }
                    });
                }
            }

            // TXT-01..TXT-03: Japanese text & typography normalization (outside fields, non-drawing)
            if ((profile.Rules.TextNormalization.Enabled || profile.Rules.Prose.Enabled) && !prot.HasDrawing)
            {
                var plainOutside = outsideTexts?[i] ?? GetPlainTextOutsideFieldsForTextRules(p);

                if (profile.Rules.TextNormalization.Enabled)
                {
                    var txtCfg = profile.Rules.TextNormalization;

                if (txtCfg.UnifyPunctuation && !string.IsNullOrEmpty(plainOutside))
                {
                    var normPunc = TextNormalizer.NormalizePunctuation(plainOutside, txtCfg.CommaStyle, txtCfg.PeriodStyle);
                    if (!string.Equals(plainOutside, normPunc, StringComparison.Ordinal))
                    {
                        diagnostics.Add(new DiagnosticItem
                        {
                            FilePath = filePath,
                            ParagraphIndex = pNum,
                            PartLocation = partLoc,
                            RuleId = "TXT-01",
                            RuleName = "句読点の統一",
                            Severity = DiagnosticSeverity.Info,
                            Message = $"句読点がルール（{txtCfg.CommaStyle} / {txtCfg.PeriodStyle}）と混在しています",
                            ExcerptText = excerpt,
                            CanAutoFix = true,
                            IsSelected = txtCfg.AutoFixPunctuation,
                            Comparisons =
                            [
                                new PropertyComparison
                                {
                                    PropertyName = "句読点",
                                    CurrentEffectiveValue = excerpt,
                                    ExpectedOrFixedValue = normPunc.Length > 60 ? normPunc[..60] + "..." : normPunc
                                }
                            ],
                            Fix = new FixDescriptor
                            {
                                Kind = FixKind.NormalizePunctuation,
                                StringParam1 = txtCfg.CommaStyle,
                                StringParam2 = txtCfg.PeriodStyle
                            }
                        });
                    }
                }

                if (txtCfg.NormalizeCharacterWidth && !string.IsNullOrEmpty(plainOutside))
                {
                    var normWidth = TextNormalizer.NormalizeWidth(
                        plainOutside,
                        txtCfg.ConvertFullWidthAlphanumericToHalfWidth,
                        txtCfg.ConvertHalfWidthKatakanaToFullWidth);
                    if (!string.Equals(plainOutside, normWidth, StringComparison.Ordinal))
                    {
                        diagnostics.Add(new DiagnosticItem
                        {
                            FilePath = filePath,
                            ParagraphIndex = pNum,
                            PartLocation = partLoc,
                            RuleId = "TXT-02",
                            RuleName = "全角・半角の統一",
                            Severity = DiagnosticSeverity.Info,
                            Message = "全角英数字または半角カタカナの表記ゆれを検出しました",
                            ExcerptText = excerpt,
                            CanAutoFix = true,
                            IsSelected = txtCfg.AutoFixCharacterWidth,
                            Comparisons =
                            [
                                new PropertyComparison
                                {
                                    PropertyName = "全角/半角",
                                    CurrentEffectiveValue = excerpt,
                                    ExpectedOrFixedValue = normWidth.Length > 60 ? normWidth[..60] + "..." : normWidth
                                }
                            ],
                            Fix = new FixDescriptor
                            {
                                Kind = FixKind.NormalizeCharacterWidth,
                                IntParam1 = txtCfg.ConvertFullWidthAlphanumericToHalfWidth ? 1 : 0,
                                IntParam2 = txtCfg.ConvertHalfWidthKatakanaToFullWidth ? 1 : 0
                            }
                        });
                    }
                }

                if (txtCfg.TrimTrailingSpaces && TextNormalizer.HasTrailingSpaces(plainText))
                {
                    diagnostics.Add(new DiagnosticItem
                    {
                        FilePath = filePath,
                        ParagraphIndex = pNum,
                        PartLocation = partLoc,
                        RuleId = "TXT-03",
                        RuleName = "行末の不要な空白除去",
                        Severity = DiagnosticSeverity.Info,
                        Message = "段落の末尾に不要な空白スペースが含まれています",
                        ExcerptText = excerpt,
                        CanAutoFix = true,
                        IsSelected = txtCfg.AutoFixTrailingSpaces,
                        Comparisons =
                        [
                            new PropertyComparison
                            {
                                PropertyName = "行末空白",
                                CurrentEffectiveValue = "末尾スペースあり",
                                ExpectedOrFixedValue = "末尾スペースを除去"
                            }
                        ],
                        Fix = new FixDescriptor { Kind = FixKind.TrimTrailingSpaces }
                    });
                }
                }

                // PRS-01..PRS-06: Japanese prose proofreading
                if (profile.Rules.Prose.Enabled && proseCtx is not null)
                {
                    JapaneseProseAnalyzer.EvaluateParagraph(
                        plainOutside, st, pNum, partLoc, excerpt, filePath,
                        profile.Rules.Prose, proseCtx, diagnostics);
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
                            ExpectedOrFixedValue = (cfg.GroupFigureWithCaption && fig.CanBeGrouped)
                                ? $"{e.NewLabel} {e.CaptionTitle} (SEQフィールド + {e.BookmarkName} + グループ化)"
                                : $"{e.NewLabel} {e.CaptionTitle} (SEQフィールド + {e.BookmarkName})"
                        }
                    ],
                    Fix = new FixDescriptor
                    {
                        Kind = FixKind.InsertMissingFigureCaption,
                        IntParam1 = fig.InsertCaptionAfterParagraphIndex,
                        IntParam2 = fig.DrawingSubIndex,
                        IntParam3 = fig.TotalFiguresInParagraph,
                        StringParam1 = e.NewLabel,
                        StringParam2 = e.BookmarkName,
                        StringParam3 = e.CaptionTitle,
                        BoolParam1 = fig.NeedsSideWrapClearBreakBeforeCaption
                    }
                });
            }
            else if (e.IsManualCaption || fig.NeedsExistingSeqCacheSync)
            {
                diagnostics.Add(new DiagnosticItem
                {
                    FilePath = filePath,
                    ParagraphIndex = e.CaptionParagraphIndex ?? e.FigureParagraphIndex,
                    PartLocation = "Body",
                    RuleId = "FIG-02",
                    RuleName = "手打ち図番のフィールド化・連番正規化",
                    Severity = DiagnosticSeverity.Warning,
                    Message = e.IsManualCaption
                        ? $"手打ち図番 '{e.OldLabel}' を正式なSEQフィールド '{e.NewLabel}' へ正規化します"
                        : $"既存図番フィールド '{e.OldLabel}' の表示番号・ブックマークを '{e.NewLabel}' へ同期します",
                    ExcerptText = $"{e.OldLabel} {e.CaptionTitle}",
                    CanAutoFix = true,
                    IsSelected = cfg.ConvertManualCaptionToField,
                    Comparisons =
                    [
                        new PropertyComparison
                        {
                            PropertyName = "図番形式",
                            CurrentEffectiveValue = e.IsManualCaption ? $"手打ち ({e.OldLabel})" : $"旧キャッシュ ({e.OldLabel})",
                            ExpectedOrFixedValue = $"SEQフィールド ({e.NewLabel}) + {e.BookmarkName}"
                        }
                    ],
                    Fix = new FixDescriptor
                    {
                        Kind = FixKind.ConvertManualCaptionToField,
                        IntParam1 = e.FigureParagraphIndex,
                        IntParam2 = fig.DrawingSubIndex,
                        IntParam3 = fig.TotalFiguresInParagraph,
                        StringParam1 = e.NewLabel,
                        StringParam2 = e.BookmarkName,
                        StringParam3 = e.CaptionTitle,
                        BoolParam1 = !fig.IsAlreadyGrouped && fig.CanBeGrouped
                    }
                });
            }

            if (fig.NeedsGroupingWithExistingCaption)
            {
                diagnostics.Add(new DiagnosticItem
                {
                    FilePath = filePath,
                    ParagraphIndex = e.FigureParagraphIndex,
                    PartLocation = "Body",
                    RuleId = "FIG-07",
                    RuleName = "図と図番のグループ化",
                    Severity = DiagnosticSeverity.Warning,
                    Message = $"図({e.NewLabel})と図番キャプションが別段落に分かれており、グループ化されていません",
                    ExcerptText = $"[図] {e.NewLabel} {e.CaptionTitle}",
                    CanAutoFix = true,
                    IsSelected = cfg.AutoFixGroupFigureWithCaption,
                    Comparisons =
                    [
                        new PropertyComparison
                        {
                            PropertyName = "図と図番の構成",
                            CurrentEffectiveValue = "別段落（分離状態）",
                            ExpectedOrFixedValue = "Word グループ化 (wpg:wgp) により一体化"
                        }
                    ],
                    Fix = new FixDescriptor
                    {
                        Kind = FixKind.GroupFigureAndExistingCaption,
                        IntParam1 = e.CaptionParagraphIndex ?? 0,
                        IntParam2 = fig.DrawingSubIndex,
                        IntParam3 = fig.TotalFiguresInParagraph
                    }
                });
            }

            if (cfg.PreventBehindTextOverlap && fig.NeedsWrapTopAndBottomFix)
            {
                diagnostics.Add(new DiagnosticItem
                {
                    FilePath = filePath,
                    ParagraphIndex = e.FigureParagraphIndex,
                    PartLocation = "Body",
                    RuleId = "FIG-06",
                    RuleName = "前面・背面・浮動図の本文隠れ・フッター重なり防止",
                    Severity = DiagnosticSeverity.Warning,
                    Message = $"図({e.NewLabel})が「前面／背面」またはページ下部フッターと重なる配置になっているため、行内フロー化・サイズ調整を行います",
                    ExcerptText = $"[前面/背面/浮動図] {e.NewLabel}",
                    CanAutoFix = true,
                    IsSelected = cfg.AutoFixBehindTextOverlap,
                    Comparisons =
                    [
                        new PropertyComparison
                        {
                            PropertyName = "図の折り返し・位置",
                            CurrentEffectiveValue = "前面 / 背面 / 浮動配置",
                            ExpectedOrFixedValue = "行内フロー化 (inline) / 上下配置・印字領域内へ調整"
                        }
                    ],
                    Fix = new FixDescriptor
                    {
                        Kind = FixKind.ConvertFloatingFigureWrapToTopAndBottom
                    }
                });
            }

            if (fig.NeedsInlineExactLineSpacingFix)
            {
                diagnostics.Add(new DiagnosticItem
                {
                    FilePath = filePath,
                    ParagraphIndex = e.FigureParagraphIndex,
                    PartLocation = "Body",
                    RuleId = "FIG-06",
                    RuleName = "行内図の「行間：固定値」による重なり・欠け防止",
                    Severity = DiagnosticSeverity.Warning,
                    Message = $"行内図({e.NewLabel})を含む段落の行間が「固定値({fig.FigureStyle.LineSpacingTwips ?? 240} twips)」のため、図が上の文章と重なるか上部が欠けます",
                    ExcerptText = $"[行内図] {e.NewLabel}",
                    CanAutoFix = true,
                    IsSelected = true,
                    Comparisons =
                    [
                        new PropertyComparison
                        {
                            PropertyName = "行間設定 (w:spacing)",
                            CurrentEffectiveValue = $"固定値 ({fig.FigureStyle.LineSpacingTwips ?? 240} twips)",
                            ExpectedOrFixedValue = "1行 / 自動 (lineRule=auto)"
                        }
                    ],
                    Fix = new FixDescriptor
                    {
                        Kind = FixKind.FixInlineFigureExactLineSpacing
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

    private static string GetPlainTextOutsideFieldsForTextRules(Paragraph p)
    {
        var sb = new System.Text.StringBuilder();
        int fieldDepth = 0;
        foreach (var child in p.ChildElements)
        {
            if (child is SimpleField) continue;
            if (child is Run run)
            {
                var fc = run.GetFirstChild<FieldChar>();
                if (fc?.FieldCharType?.Value == FieldCharValues.Begin) { fieldDepth++; continue; }
                if (fc?.FieldCharType?.Value == FieldCharValues.End) { if (fieldDepth > 0) fieldDepth--; continue; }
                if (fieldDepth == 0)
                {
                    foreach (var t in run.Elements<Text>())
                        sb.Append(t.Text);
                }
            }
        }
        return sb.ToString();
    }

    private static void EmitTableDiagnostics(
        TableAndCrossRefResolution tblRes,
        LinterProfile profile,
        string filePath,
        List<DiagnosticItem> diagnostics)
    {
        var cfg = profile.Rules.Tables;
        if (!cfg.Enabled) return;

        foreach (var tbl in tblRes.Tables)
        {
            var e = tbl.Entry;
            if (!e.HasCaption)
            {
                diagnostics.Add(new DiagnosticItem
                {
                    FilePath = filePath,
                    ParagraphIndex = tbl.AnchorParagraphIndex,
                    TableIndex = tbl.TableIndex,
                    PartLocation = "TableElement",
                    RuleId = "TBL-01",
                    RuleName = "表番号の欠落検出・自動追加",
                    Severity = DiagnosticSeverity.Error,
                    Message = $"表 #{tbl.TableIndex} に表番号キャプションがありません（自動追加候補: {e.NewLabel}）",
                    ExcerptText = $"[表 #{tbl.TableIndex}]",
                    CanAutoFix = true,
                    IsSelected = cfg.AutoAddMissingCaption,
                    Comparisons =
                    [
                        new PropertyComparison
                        {
                            PropertyName = "表番号キャプション",
                            CurrentEffectiveValue = "なし",
                            ExpectedOrFixedValue = $"{e.NewLabel} {e.CaptionTitle} (SEQ表 + {e.BookmarkName})"
                        }
                    ],
                    Fix = new FixDescriptor
                    {
                        Kind = FixKind.InsertMissingTableCaption,
                        IntParam1 = tbl.TableIndex,
                        StringParam1 = e.NewLabel,
                        StringParam2 = e.BookmarkName,
                        StringParam3 = e.CaptionTitle
                    }
                });
            }
            else if (e.IsManualCaption || tbl.NeedsExistingSeqCacheSync)
            {
                diagnostics.Add(new DiagnosticItem
                {
                    FilePath = filePath,
                    ParagraphIndex = e.CaptionParagraphIndex ?? tbl.AnchorParagraphIndex,
                    TableIndex = tbl.TableIndex,
                    PartLocation = "Body",
                    RuleId = "TBL-02",
                    RuleName = "手打ち表番号のフィールド化・連番正規化",
                    Severity = DiagnosticSeverity.Warning,
                    Message = e.IsManualCaption
                        ? $"手打ち表番号 '{e.OldLabel}' を正式なSEQフィールド '{e.NewLabel}' へ正規化します"
                        : $"既存表番号フィールド '{e.OldLabel}' の表示番号・ブックマークを '{e.NewLabel}' へ同期します",
                    ExcerptText = $"{e.OldLabel} {e.CaptionTitle}",
                    CanAutoFix = true,
                    IsSelected = cfg.ConvertManualCaptionToField,
                    Comparisons =
                    [
                        new PropertyComparison
                        {
                            PropertyName = "表番号形式",
                            CurrentEffectiveValue = $"手打ち ({e.OldLabel})",
                            ExpectedOrFixedValue = $"SEQフィールド ({e.NewLabel}) + {e.BookmarkName}"
                        }
                    ],
                    Fix = new FixDescriptor
                    {
                        Kind = FixKind.ConvertManualTableCaptionToField,
                        StringParam1 = e.NewLabel,
                        StringParam2 = e.BookmarkName,
                        StringParam3 = e.CaptionTitle
                    }
                });
            }

            if (tbl.NeedsHeaderRowRepeat || tbl.NeedsCantSplit || tbl.NeedsAlignmentFix || tbl.NeedsCaptionKeepNext ||
                tbl.NeedsRowHeightUnclipForDrawing || tbl.NeedsCellFloatingWrapFix)
            {
                var issues = new List<string>();
                if (tbl.NeedsHeaderRowRepeat) issues.Add("タイトル行の繰り返し(tblHeader)");
                if (tbl.NeedsCantSplit) issues.Add("行の分割防止(cantSplit)");
                if (tbl.NeedsAlignmentFix) issues.Add($"配置({cfg.Alignment})");
                if (tbl.NeedsCaptionKeepNext) issues.Add("キャプション分離防止(keepNext)");
                if (tbl.NeedsRowHeightUnclipForDrawing) issues.Add("図を含む行の高さ固定解除(atLeast)");
                if (tbl.NeedsCellFloatingWrapFix) issues.Add("セル内浮動図の重なり防止");

                bool autoFixLayout = (tbl.NeedsHeaderRowRepeat && cfg.AutoFixRepeatHeaderRow) ||
                                     (tbl.NeedsCantSplit && cfg.AutoFixPreventRowSplit) ||
                                     (tbl.NeedsAlignmentFix && cfg.AutoFixTableAlignment) ||
                                     tbl.NeedsCaptionKeepNext ||
                                     tbl.NeedsRowHeightUnclipForDrawing ||
                                     tbl.NeedsCellFloatingWrapFix;

                diagnostics.Add(new DiagnosticItem
                {
                    FilePath = filePath,
                    ParagraphIndex = tbl.AnchorParagraphIndex,
                    TableIndex = tbl.TableIndex,
                    PartLocation = "TableElement",
                    RuleId = "TBL-04",
                    RuleName = "表の配置・タイトル行繰り返し・行分割防止",
                    Severity = DiagnosticSeverity.Warning,
                    Message = $"表 #{tbl.TableIndex} ({e.NewLabel}) にレイアウト設定が不足しています: {string.Join("・", issues)}",
                    ExcerptText = $"[表 #{tbl.TableIndex}] {e.NewLabel}",
                    CanAutoFix = true,
                    IsSelected = autoFixLayout,
                    Comparisons =
                    [
                        new PropertyComparison
                        {
                            PropertyName = "表レイアウト",
                            CurrentEffectiveValue = string.Join(", ", issues) + " 未設定/不一致",
                            ExpectedOrFixedValue = $"配置={cfg.Alignment}, 先頭行繰り返し, 行分割防止"
                        }
                    ],
                    Fix = new FixDescriptor
                    {
                        Kind = FixKind.ConfigureTableLayoutAndHeader,
                        IntParam1 = tbl.TableIndex,
                        IntParam2 = e.CaptionParagraphIndex ?? 0,
                        StringParam1 = cfg.Alignment,
                        BoolParam1 = tbl.NeedsHeaderRowRepeat
                    }
                });
            }
        }

        foreach (var cref in tblRes.CrossRefIssues)
        {
            if (cref.IsBroken)
            {
                if (!cfg.DetectBrokenAndUnreferenced) continue;
                diagnostics.Add(new DiagnosticItem
                {
                    FilePath = filePath,
                    ParagraphIndex = cref.ParagraphIndex,
                    PartLocation = "Body",
                    RuleId = "TBL-05",
                    RuleName = "リンク切れ・未参照表の検出",
                    Severity = DiagnosticSeverity.Error,
                    Message = $"存在しない表番号またはリンク切れの参照 ('{cref.MatchedText}') があります",
                    ExcerptText = cref.ExcerptText,
                    CanAutoFix = false,
                    IsSelected = false,
                    Comparisons =
                    [
                        new PropertyComparison
                        {
                            PropertyName = "表相互参照",
                            CurrentEffectiveValue = cref.MatchedText,
                            ExpectedOrFixedValue = "手動確認が必要（参照先の表が存在しません）"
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
                    RuleId = "TBL-03",
                    RuleName = "表番号参照（相互参照）の自動更新・リンク化",
                    Severity = DiagnosticSeverity.Warning,
                    Message = cref.IsExistingField
                        ? $"表参照キャッシュが古い値です ('{cref.MatchedText}' → '{cref.ExpectedDisplayText}')"
                        : $"手打ちの表参照 '{cref.MatchedText}' をREFフィールド '{cref.ExpectedDisplayText}' へ置換します",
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
            foreach (var unref in tblRes.UnreferencedTables)
            {
                diagnostics.Add(new DiagnosticItem
                {
                    FilePath = filePath,
                    ParagraphIndex = unref.FigureParagraphIndex,
                    PartLocation = "Body",
                    RuleId = "TBL-05",
                    RuleName = "リンク切れ・未参照表の検出",
                    Severity = DiagnosticSeverity.Info,
                    Message = $"表 '{unref.NewLabel}' は本文から一度も参照されていません",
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

    private static void EvaluateSecurityRules(
        WordprocessingDocument doc,
        MainDocumentPart mainPart,
        IReadOnlyList<Paragraph> bodyParagraphs,
        LinterProfile profile,
        string filePath,
        List<DiagnosticItem> diagnostics)
    {
        var sec = profile.Rules.Security;
        if (!sec.Enabled) return;

        // SEC-01: Document metadata (Creator, LastModifiedBy, Company, etc.)
        if (sec.InspectMetadata)
        {
            var foundProps = new List<string>();
            var pkg = doc.PackageProperties;
            if (!string.IsNullOrWhiteSpace(pkg.Creator)) foundProps.Add("作成者(Creator)");
            if (!string.IsNullOrWhiteSpace(pkg.LastModifiedBy)) foundProps.Add("最終更新者(LastModifiedBy)");
            if (!string.IsNullOrWhiteSpace(pkg.Subject)) foundProps.Add("件名(Subject)");
            if (!string.IsNullOrWhiteSpace(pkg.Keywords)) foundProps.Add("キーワード(Keywords)");

            var ext = doc.ExtendedFilePropertiesPart?.Properties;
            if (!string.IsNullOrWhiteSpace(ext?.Company?.Text)) foundProps.Add("会社名(Company)");
            if (!string.IsNullOrWhiteSpace(ext?.Manager?.Text)) foundProps.Add("管理者(Manager)");

            if (foundProps.Count > 0)
            {
                diagnostics.Add(new DiagnosticItem
                {
                    FilePath = filePath,
                    ParagraphIndex = 0,
                    PartLocation = "Metadata",
                    RuleId = "SEC-01",
                    RuleName = "文書メタデータ（個人情報）の検査・除去",
                    Severity = DiagnosticSeverity.Warning,
                    Message = $"文書プロパティにメタデータが残っています: {string.Join("・", foundProps)}",
                    ExcerptText = string.Join(", ", foundProps),
                    CanAutoFix = true,
                    IsSelected = sec.AutoFixMetadata,
                    Comparisons =
                    [
                        new PropertyComparison
                        {
                            PropertyName = "文書プロパティ",
                            CurrentEffectiveValue = $"設定あり ({string.Join(", ", foundProps)})",
                            ExpectedOrFixedValue = "社外提出向けにクリア"
                        }
                    ],
                    Fix = new FixDescriptor { Kind = FixKind.ScrubDocumentMetadata }
                });
            }
        }

        // SEC-02: Residual Word comments
        if (sec.InspectComments)
        {
            int commentCount = mainPart.WordprocessingCommentsPart?.Comments?.Elements<Comment>().Count() ?? 0;
            if (commentCount > 0)
            {
                diagnostics.Add(new DiagnosticItem
                {
                    FilePath = filePath,
                    ParagraphIndex = 0,
                    PartLocation = "Metadata",
                    RuleId = "SEC-02",
                    RuleName = "残存コメントの検出・除去",
                    Severity = DiagnosticSeverity.Warning,
                    Message = $"文書内に未解決の Word コメントが {commentCount} 件残っています",
                    ExcerptText = $"コメント {commentCount} 件",
                    CanAutoFix = true,
                    IsSelected = sec.AutoFixComments,
                    Comparisons =
                    [
                        new PropertyComparison
                        {
                            PropertyName = "文書内コメント",
                            CurrentEffectiveValue = $"{commentCount} 件残存",
                            ExpectedOrFixedValue = "すべてのコメントを削除"
                        }
                    ],
                    Fix = new FixDescriptor { Kind = FixKind.RemoveExistingComments }
                });
            }
        }

        // SEC-03: Residual Track Changes
        if (sec.InspectTrackedChanges && mainPart.Document?.Body is { } body)
        {
            int revCount = body.Descendants<InsertedRun>().Count() +
                           body.Descendants<DeletedRun>().Count() +
                           body.Descendants<ParagraphPropertiesChange>().Count() +
                           body.Descendants<RunPropertiesChange>().Count();
            if (revCount > 0)
            {
                diagnostics.Add(new DiagnosticItem
                {
                    FilePath = filePath,
                    ParagraphIndex = 0,
                    PartLocation = "Metadata",
                    RuleId = "SEC-03",
                    RuleName = "未承諾の変更履歴の検出・確定",
                    Severity = DiagnosticSeverity.Warning,
                    Message = $"文書内に未承諾の変更履歴 (Track Changes) が {revCount} 箇所残っています",
                    ExcerptText = $"変更履歴 {revCount} 箇所",
                    CanAutoFix = true,
                    IsSelected = sec.AutoFixTrackedChanges,
                    Comparisons =
                    [
                        new PropertyComparison
                        {
                            PropertyName = "残存変更履歴",
                            CurrentEffectiveValue = $"{revCount} 箇所",
                            ExpectedOrFixedValue = "変更をすべて承諾して確定"
                        }
                    ],
                    Fix = new FixDescriptor { Kind = FixKind.AcceptExistingRevisions }
                });
            }
        }

        // SEC-04: Hidden text (<w:vanish/>)
        if (sec.InspectHiddenText)
        {
            for (int i = 0; i < bodyParagraphs.Count; i++)
            {
                var p = bodyParagraphs[i];
                bool hasHidden = p.Elements<Run>().Any(r =>
                    r.RunProperties?.Vanish is { } v && (v.Val is null || v.Val.Value));
                if (hasHidden)
                {
                    diagnostics.Add(new DiagnosticItem
                    {
                        FilePath = filePath,
                        ParagraphIndex = i + 1,
                        PartLocation = "Body",
                        RuleId = "SEC-04",
                        RuleName = "隠し文字の検出・除去",
                        Severity = DiagnosticSeverity.Warning,
                        Message = "段落内に非表示の隠し文字 (<w:vanish/>) が含まれています",
                        ExcerptText = OpenXmlHelpers.GetTruncatedExcerpt(p),
                        CanAutoFix = true,
                        IsSelected = sec.AutoFixHiddenText,
                        Comparisons =
                        [
                            new PropertyComparison
                            {
                                PropertyName = "隠し文字",
                                CurrentEffectiveValue = "含まれる",
                                ExpectedOrFixedValue = "隠し文字を削除"
                            }
                        ],
                        Fix = new FixDescriptor { Kind = FixKind.RemoveHiddenText }
                    });
                }
            }
        }
    }

    private static void BuildOutlineTree(
        IReadOnlyList<Paragraph> bodyParagraphs,
        IReadOnlyList<EffectiveParagraphStyle> bodyStyles,
        CaptionAndCrossRefResolution figRes,
        TableAndCrossRefResolution tblRes,
        AnalysisResult result)
    {
        var violationCountByPara = result.Diagnostics
            .Where(d => d.PartLocation == "Body" && d.ParagraphIndex > 0)
            .GroupBy(d => d.ParagraphIndex)
            .ToDictionary(g => g.Key, g => g.Count());

        var figByPara = figRes.Figures
            .GroupBy(f => f.Entry.FigureParagraphIndex)
            .ToDictionary(g => g.Key, g => g.Select(f => f.Entry).ToList());
        var tblByAnchor = tblRes.Tables
            .GroupBy(t => t.AnchorParagraphIndex)
            .ToDictionary(g => g.Key, g => g.ToList());

        var root = new DocumentOutlineNode
        {
            Title = Path.GetFileName(result.FilePath),
            Kind = OutlineNodeKind.Document,
            HeadingLevel = 0,
            ParagraphIndex = 0,
            ViolationCount = result.Diagnostics.Count(d => d.PartLocation is "Style" or "Metadata")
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
            else if (figByPara.TryGetValue(pNum, out var figEntries))
            {
                foreach (var figEntry in figEntries)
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
            }
            else if (pViolations > 0)
            {
                stack.Peek().ViolationCount += pViolations;
            }

            if (tblByAnchor.TryGetValue(pNum, out var anchoredTables))
            {
                foreach (var tblCtx in anchoredTables)
                {
                    var te = tblCtx.Entry;
                    int tblViol = result.Diagnostics.Count(d => d.TableIndex == tblCtx.TableIndex);
                    stack.Peek().Children.Add(new DocumentOutlineNode
                    {
                        Title = $"[表] {te.NewLabel} {(te.CaptionTitle == "[タイトルを入力]" ? "" : te.CaptionTitle)}".Trim(),
                        Kind = OutlineNodeKind.Table,
                        HeadingLevel = 99,
                        ParagraphIndex = pNum,
                        ViolationCount = tblViol
                    });
                }
            }
        }

        result.OutlineNodes.Add(root);
    }
}
