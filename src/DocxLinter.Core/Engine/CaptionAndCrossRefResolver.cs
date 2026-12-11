using System.Globalization;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxLinter.Core.Models;

namespace DocxLinter.Core.Engine;

public sealed class FigureContext
{
    public FigureMapEntry Entry { get; init; } = new();
    public Paragraph FigureParagraph { get; init; } = null!;
    public Paragraph? CaptionParagraph { get; init; }
    public EffectiveParagraphStyle FigureStyle { get; init; } = null!;
    public EffectiveParagraphStyle? CaptionStyle { get; init; }
    public bool NeedsAlignmentFix { get; set; }
    public bool NeedsKeepNextFix { get; set; }
    public bool NeedsWrapTopAndBottomFix { get; set; }
    public bool NeedsInlineExactLineSpacingFix { get; set; }
    public bool NeedsSideWrapClearBreakBeforeCaption { get; set; }
    public bool NeedsExistingSeqCacheSync { get; set; }
    public bool IsFloatingOnlyFigure { get; set; }
    public bool IsAlreadyGrouped { get; set; }
    public bool CanBeGrouped { get; set; }
    public bool NeedsGroupingWithExistingCaption { get; set; }
    public int InsertCaptionAfterParagraphIndex { get; set; }
    public int DrawingSubIndex { get; init; }
    public int TotalFiguresInParagraph { get; init; } = 1;
}

public sealed class CrossRefIssue
{
    public int ParagraphIndex { get; init; }
    public Paragraph Paragraph { get; init; } = null!;
    public bool IsBroken { get; init; }
    public bool IsExistingField { get; init; }
    public string MatchedText { get; init; } = "";
    public string? ExistingBookmark { get; init; }
    public FigureMapEntry? TargetFigure { get; init; }
    public string? ExpectedDisplayText { get; init; }
    public string ExcerptText { get; init; } = "";
}

public sealed class CaptionAndCrossRefResolution
{
    public List<FigureContext> Figures { get; } = [];
    public List<CrossRefIssue> CrossRefIssues { get; } = [];
    public List<FigureMapEntry> UnreferencedFigures { get; } = [];
}

public sealed class CaptionAndCrossRefResolver
{
    private static readonly Regex ManualCaptionRegex = new(
        @"^\s*(?<prefix>図|Fig\.?|Figure)\s*(?<num>[0-9０-９]+(?:[\-\.－．][0-9０-９]+)?)(?:[\s　:：・]+(?<title>.*))?$",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private static readonly Regex ManualRefRegex = new(
        @"(?<full>(?<prefix>図|Fig\.?|Figure)\s*(?<num>[0-9０-９]+(?:[\-\.－．][0-9０-９]+)?))",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private static readonly Regex HeadingManualNumRegex = new(
        @"^\s*(?:第\s*(?<ch>[0-9０-９]+)\s*章|(?<ch2>[0-9０-９]+)(?:\.[0-9０-９]+)*[\.\s　])",
        RegexOptions.Compiled);

    private static readonly Regex BodyParticleAfterFigureRegex = new(
        @"^(?:は[、,\s　]|が[、,\s　]|を|では|には|とは|において|について|から|より)|^(?:は|が).*(?:。|示す|表す|である|です|ます)",
        RegexOptions.Compiled);

    public static bool IsLikelyManualFigureCaptionText(string text, out Match match)
    {
        match = Match.Empty;
        if (string.IsNullOrWhiteSpace(text) || text.Length > 100)
            return false;

        if (text.Contains("を参照", StringComparison.Ordinal) ||
            text.Contains("参照のこと", StringComparison.Ordinal) ||
            text.Contains("に示す", StringComparison.Ordinal) ||
            text.Contains("に示すように", StringComparison.Ordinal) ||
            text.Contains("のとおり", StringComparison.Ordinal) ||
            text.Contains("の通り", StringComparison.Ordinal))
        {
            return false;
        }

        var m = ManualCaptionRegex.Match(text);
        if (!m.Success) return false;

        string title = m.Groups["title"].Value.Trim();
        if (!string.IsNullOrEmpty(title))
        {
            if (BodyParticleAfterFigureRegex.IsMatch(title))
                return false;

            if (text.EndsWith('。') || text.EndsWith('！') || text.EndsWith('？'))
            {
                if (Regex.IsMatch(title, @"(?:示す|表す|ある|いる|なる|する|れる|ます|です)[。！？]$"))
                    return false;
            }
        }

        match = m;
        return true;
    }

    public CaptionAndCrossRefResolution Resolve(
        IReadOnlyList<Paragraph> bodyParagraphs,
        IReadOnlyList<EffectiveParagraphStyle> bodyStyles,
        IReadOnlyList<ParagraphProtectionInfo> protections,
        FiguresRuleConfig config,
        NumberingResolver numbering,
        FloatingLayoutZones? floatingZones = null)
    {
        var result = new CaptionAndCrossRefResolution();
        if (!config.Enabled || bodyParagraphs.Count == 0)
            return result;

        // Collect all existing bookmarks in body and index paragraphs
        var paraToIdx = new Dictionary<Paragraph, int>(bodyParagraphs.Count);
        var existingBookmarks = new Dictionary<string, Paragraph>(StringComparer.Ordinal);
        int maxBookmarkId = 0;
        for (int idx = 0; idx < bodyParagraphs.Count; idx++)
        {
            var p = bodyParagraphs[idx];
            paraToIdx[p] = idx;
            foreach (var bs in p.Descendants<BookmarkStart>())
            {
                var name = bs.Name?.Value;
                if (!string.IsNullOrEmpty(name))
                    existingBookmarks[name] = p;
                if (int.TryParse(bs.Id?.Value, out var bid))
                    maxBookmarkId = Math.Max(maxBookmarkId, bid);
            }
        }

        // First pass: track chapter numbers & discover qualifying figures and adjacent captions
        int currentChapter = 0;
        int seqInChapterOrDoc = 0;
        int nextRefSeq = 1;
        bool captionAbove = config.CaptionPosition.Equals("Above", StringComparison.OrdinalIgnoreCase);

        var captionParagraphIndices = new HashSet<int>();
        var figureByNormalizedOldNum = new Dictionary<string, FigureMapEntry>(StringComparer.OrdinalIgnoreCase);
        var figureByBookmark = new Dictionary<string, FigureMapEntry>(StringComparer.Ordinal);

        numbering.ResetCounters();

        for (int i = 0; i < bodyParagraphs.Count; i++)
        {
            var p = bodyParagraphs[i];
            var st = bodyStyles[i];
            var prot = protections[i];

            if (st.HeadingLevel == config.ChapterHeadingLevel)
            {
                int? parsedChapter = null;
                if (st.NumId is int nid && nid > 0)
                {
                    var numStr = numbering.AdvanceCounterAndFormat(nid, st.Ilvl ?? 0);
                    if (int.TryParse(numStr, out var ch)) parsedChapter = ch;
                }
                if (!parsedChapter.HasValue)
                {
                    var hText = OpenXmlHelpers.GetParagraphPlainText(p);
                    var hm = HeadingManualNumRegex.Match(hText);
                    if (hm.Success)
                    {
                        var raw = hm.Groups["ch"].Success ? hm.Groups["ch"].Value : hm.Groups["ch2"].Value;
                        if (int.TryParse(OpenXmlHelpers.NormalizeDigits(raw), out var ch))
                            parsedChapter = ch;
                    }
                }
                currentChapter = parsedChapter ?? (currentChapter + 1);
                if (config.IncludeChapterNumber)
                    seqInChapterOrDoc = 0;
            }
            else if (st.NumId is int otherNid && otherNid > 0 && st.HeadingLevel.HasValue)
            {
                numbering.AdvanceCounterAndFormat(otherNid, st.Ilvl ?? 0);
            }

            var qualEls = OpenXmlHelpers.GetQualifyingFigureElements(p, config.MinImageWidthPt, config.MinImageHeightPt);
            if (qualEls.Count == 0)
                continue;

            for (int subIdx = 0; subIdx < qualEls.Count; subIdx++)
            {
                var figEl = qualEls[subIdx];
                seqInChapterOrDoc++;
                int chapDisplay = currentChapter > 0 ? currentChapter : 1;
                string expectedLabel = config.IncludeChapterNumber
                    ? $"{config.LabelPrefix}{chapDisplay}{config.ChapterSeparator}{seqInChapterOrDoc}"
                    : $"{config.LabelPrefix}{seqInChapterOrDoc}";

                Paragraph? captionPara = null;
                EffectiveParagraphStyle? captionStyle = null;
                bool hasCaption = false;
                bool isManualCaption = false;
                bool needsSeqCacheSync = false;
                bool isAlreadyGrouped = false;
                bool canBeGrouped = false;
                bool hasEmptyGapToCaption = false;
                int? resolvedCaptionIdx = null;
                string? oldLabel = null;
                string captionTitle = "";
                string? existingBmName = null;

                if (FigureGroupBuilder.TryFindGroupedCaptionOnElement(figEl, config.CaptionStyleId, out var groupedCapPara) &&
                    groupedCapPara is not null)
                {
                    isAlreadyGrouped = true;
                    hasCaption = true;
                    captionPara = groupedCapPara;
                    if (paraToIdx.TryGetValue(groupedCapPara, out int gIdx))
                    {
                        resolvedCaptionIdx = gIdx;
                        captionStyle = bodyStyles[gIdx];
                        captionParagraphIndices.Add(gIdx);
                    }

                    var candFields = FieldBuilder.ParseFields(groupedCapPara);
                    var candText = OpenXmlHelpers.GetParagraphPlainText(groupedCapPara).Trim();
                    bool hasSeq = candFields.Any(f => f.FieldType == ParsedFieldType.Seq);
                    isManualCaption = !hasSeq;

                    var m = ManualCaptionRegex.Match(candText);
                    if (m.Success)
                    {
                        oldLabel = $"{m.Groups["prefix"].Value} {OpenXmlHelpers.NormalizeDigits(m.Groups["num"].Value)}".Trim();
                        captionTitle = m.Groups["title"].Value.Trim();
                    }
                    else
                    {
                        captionTitle = candText;
                    }

                    existingBmName = groupedCapPara.Descendants<BookmarkStart>()
                        .Select(b => b.Name?.Value)
                        .FirstOrDefault(n => !string.IsNullOrEmpty(n) && n.StartsWith("_Ref", StringComparison.Ordinal));

                    if (hasSeq)
                    {
                        var normOld = oldLabel is not null ? NormalizeLabelForCompare(oldLabel) : "";
                        var normExp = NormalizeLabelForCompare(expectedLabel);
                        if (existingBmName is null || !string.Equals(normOld, normExp, StringComparison.Ordinal))
                        {
                            needsSeqCacheSync = true;
                        }
                    }
                }
                else
                {
                    canBeGrouped = FigureGroupBuilder.CanGroupFigureElement(p, figEl);
                    bool checkExternalAdjacent = captionAbove ? (subIdx == 0) : (subIdx == qualEls.Count - 1);

                    int adjIdx = -1;
                    if (checkExternalAdjacent)
                    {
                        adjIdx = captionAbove ? i - 1 : i + 1;
                        if (!captionAbove && prot.HasBehindTextOrNoWrapDrawing &&
                            floatingZones is not null &&
                            floatingZones.LastSpacerParagraphIndexBelow.TryGetValue(i, out int lastSpacer) &&
                            lastSpacer > i && lastSpacer + 1 < bodyParagraphs.Count)
                        {
                            adjIdx = lastSpacer + 1;
                        }
                        else if (!captionAbove && adjIdx >= 0 && adjIdx < bodyParagraphs.Count &&
                                 OpenXmlHelpers.IsEmptyParagraph(bodyParagraphs[adjIdx]) &&
                                 prot.HasBehindTextOrNoWrapDrawing)
                        {
                            int scan = adjIdx;
                            while (scan < bodyParagraphs.Count && OpenXmlHelpers.IsEmptyParagraph(bodyParagraphs[scan]))
                                scan++;
                            if (scan < bodyParagraphs.Count)
                                adjIdx = scan;
                        }
                        else if (!captionAbove && prot.HasSideWrapFloatingDrawing && !prot.HasBehindTextOrNoWrapDrawing)
                        {
                            bool immediateIsCaption = false;
                            if (adjIdx >= 0 && adjIdx < bodyParagraphs.Count)
                            {
                                var immText = OpenXmlHelpers.GetParagraphPlainText(bodyParagraphs[adjIdx]).Trim();
                                var immFields = FieldBuilder.ParseFields(bodyParagraphs[adjIdx]);
                                immediateIsCaption = immFields.Any(f => f.FieldType == ParsedFieldType.Seq) ||
                                                     IsLikelyManualFigureCaptionText(immText, out _);
                            }

                            if (!immediateIsCaption)
                            {
                                int maxScan = i + 1;
                                if (floatingZones is not null &&
                                    floatingZones.LastSideWrapSpanParagraphIndexBelow.TryGetValue(i, out int spanEnd))
                                {
                                    maxScan = Math.Min(bodyParagraphs.Count - 1, spanEnd + 2);
                                }
                                for (int scan = i + 1; scan <= maxScan && scan < bodyParagraphs.Count; scan++)
                                {
                                    if (bodyStyles[scan].HeadingLevel.HasValue ||
                                        protections[scan].IsQualifyingFigure(config.MinImageWidthPt, config.MinImageHeightPt))
                                        break;
                                    var sText = OpenXmlHelpers.GetParagraphPlainText(bodyParagraphs[scan]).Trim();
                                    var sFields = FieldBuilder.ParseFields(bodyParagraphs[scan]);
                                    bool sHasSeq = sFields.Any(f => f.FieldType == ParsedFieldType.Seq);
                                    bool sIsCapStyle = bodyStyles[scan].CanonicalStyleKey.Equals("Caption", StringComparison.OrdinalIgnoreCase) ||
                                                       string.Equals(bodyStyles[scan].StyleId, config.CaptionStyleId, StringComparison.OrdinalIgnoreCase);
                                    if (sHasSeq ||
                                        (sIsCapStyle && !string.IsNullOrWhiteSpace(sText)) ||
                                        IsLikelyManualFigureCaptionText(sText, out _))
                                    {
                                        adjIdx = scan;
                                        break;
                                    }
                                }
                            }
                        }
                        else if (adjIdx >= 0 && adjIdx < bodyParagraphs.Count &&
                                 OpenXmlHelpers.IsEmptyParagraph(bodyParagraphs[adjIdx]))
                        {
                            // Peek past up to 2 accidental blank paragraphs between inline figure and caption
                            int dir = captionAbove ? -1 : 1;
                            int scan = adjIdx;
                            int emptyCount = 0;
                            while (scan >= 0 && scan < bodyParagraphs.Count &&
                                   emptyCount < 2 &&
                                   OpenXmlHelpers.IsEmptyParagraph(bodyParagraphs[scan]))
                            {
                                emptyCount++;
                                scan += dir;
                            }
                            if (scan >= 0 && scan < bodyParagraphs.Count &&
                                !captionParagraphIndices.Contains(scan) &&
                                ReferenceEquals(bodyParagraphs[scan].Parent, p.Parent) &&
                                !bodyStyles[scan].HeadingLevel.HasValue &&
                                !protections[scan].IsQualifyingFigure(config.MinImageWidthPt, config.MinImageHeightPt))
                            {
                                var sText = OpenXmlHelpers.GetParagraphPlainText(bodyParagraphs[scan]).Trim();
                                var sFields = FieldBuilder.ParseFields(bodyParagraphs[scan]);
                                bool sHasSeq = sFields.Any(f => f.FieldType == ParsedFieldType.Seq);
                                bool sIsCapStyle = bodyStyles[scan].CanonicalStyleKey.Equals("Caption", StringComparison.OrdinalIgnoreCase) ||
                                                   string.Equals(bodyStyles[scan].StyleId, config.CaptionStyleId, StringComparison.OrdinalIgnoreCase);
                                if (sHasSeq ||
                                    (sIsCapStyle && !string.IsNullOrWhiteSpace(sText)) ||
                                    IsLikelyManualFigureCaptionText(sText, out _))
                                {
                                    adjIdx = scan;
                                    hasEmptyGapToCaption = true;
                                }
                            }
                        }
                    }

                    if (adjIdx >= 0 && adjIdx < bodyParagraphs.Count && !captionParagraphIndices.Contains(adjIdx))
                    {
                        var candidate = bodyParagraphs[adjIdx];
                        var candStyle = bodyStyles[adjIdx];
                        var candFields = FieldBuilder.ParseFields(candidate);
                        var candText = OpenXmlHelpers.GetParagraphPlainText(candidate).Trim();

                        bool hasSeq = candFields.Any(f => f.FieldType == ParsedFieldType.Seq);
                        bool isCaptionStyle = candStyle.CanonicalStyleKey.Equals("Caption", StringComparison.OrdinalIgnoreCase) ||
                                              string.Equals(candStyle.StyleId, config.CaptionStyleId, StringComparison.OrdinalIgnoreCase);

                        if (hasSeq || (isCaptionStyle && !protections[adjIdx].IsQualifyingFigure(config.MinImageWidthPt, config.MinImageHeightPt) && !string.IsNullOrWhiteSpace(candText)))
                        {
                            hasCaption = true;
                            captionPara = candidate;
                            captionStyle = candStyle;
                            resolvedCaptionIdx = adjIdx;
                            isManualCaption = !hasSeq;
                            captionParagraphIndices.Add(adjIdx);

                            var m = ManualCaptionRegex.Match(candText);
                            if (m.Success)
                            {
                                oldLabel = $"{m.Groups["prefix"].Value} {OpenXmlHelpers.NormalizeDigits(m.Groups["num"].Value)}".Trim();
                                captionTitle = m.Groups["title"].Value.Trim();
                            }
                            else
                            {
                                captionTitle = candText;
                            }

                            existingBmName = candidate.Descendants<BookmarkStart>()
                                .Select(b => b.Name?.Value)
                                .FirstOrDefault(n => !string.IsNullOrEmpty(n) && n.StartsWith("_Ref", StringComparison.Ordinal));

                            if (hasSeq)
                            {
                                var normOld = oldLabel is not null ? NormalizeLabelForCompare(oldLabel) : "";
                                var normExp = NormalizeLabelForCompare(expectedLabel);
                                if (existingBmName is null || !string.Equals(normOld, normExp, StringComparison.Ordinal))
                                {
                                    needsSeqCacheSync = true;
                                }
                            }
                        }
                        else if (IsLikelyManualFigureCaptionText(candText, out var m))
                        {
                            hasCaption = true;
                            isManualCaption = true;
                            captionPara = candidate;
                            captionStyle = candStyle;
                            resolvedCaptionIdx = adjIdx;
                            captionParagraphIndices.Add(adjIdx);
                            oldLabel = m.Groups["prefix"].Value + OpenXmlHelpers.NormalizeDigits(m.Groups["num"].Value);
                            captionTitle = m.Groups["title"].Value.Trim();
                            existingBmName = candidate.Descendants<BookmarkStart>()
                                .Select(b => b.Name?.Value)
                                .FirstOrDefault(n => !string.IsNullOrEmpty(n) && n.StartsWith("_Ref", StringComparison.Ordinal));
                        }
                    }
                }

                string bmName = existingBmName ?? $"_RefDocxLinter{nextRefSeq++:D4}";
                while (existingBmName is null && existingBookmarks.ContainsKey(bmName))
                {
                    bmName = $"_RefDocxLinter{nextRefSeq++:D4}";
                }

                var entry = new FigureMapEntry
                {
                    FigureParagraphIndex = i + 1,
                    CaptionParagraphIndex = resolvedCaptionIdx.HasValue ? resolvedCaptionIdx.Value + 1 : null,
                    OldLabel = oldLabel,
                    NewLabel = expectedLabel,
                    BookmarkName = bmName,
                    CaptionTitle = string.IsNullOrWhiteSpace(captionTitle) ? "[タイトルを入力]" : captionTitle,
                    HasCaption = hasCaption,
                    IsManualCaption = isManualCaption,
                    ChapterNumber = chapDisplay.ToString(CultureInfo.InvariantCulture),
                    SequenceInChapterOrDoc = seqInChapterOrDoc
                };

                bool isFloatingOnly = prot.HasFloatingDrawing && !prot.HasInlineDrawing;
                bool needsWrapTopAndBottom = subIdx == 0 &&
                                             config.PreventBehindTextOverlap &&
                                             floatingZones?.ParagraphsNeedingWrapConversion.Contains(i) == true;
                bool needsInlineExactFix = subIdx == 0 &&
                                           config.FixInlineExactLineSpacing &&
                                           prot.HasInlineDrawing &&
                                           string.Equals(st.LineRule, "exact", StringComparison.OrdinalIgnoreCase) &&
                                           OpenXmlHelpers.PointsToTwips(prot.MaxImageHeightPt) > (st.LineSpacingTwips ?? 240);

                int insertAfterParaIdx = i + 1;
                bool needsSideWrapClearBreak = false;
                if (!captionAbove &&
                    subIdx == qualEls.Count - 1 &&
                    !(needsWrapTopAndBottom && config.AutoFixBehindTextOverlap) &&
                    floatingZones is not null)
                {
                    if (prot.HasSideWrapFloatingDrawing && !prot.HasBehindTextOrNoWrapDrawing &&
                        floatingZones.LastSideWrapSpanParagraphIndexBelow.TryGetValue(i, out int sideEnd))
                    {
                        insertAfterParaIdx = sideEnd + 1;
                        needsSideWrapClearBreak = !hasCaption && floatingZones.SideWrapParagraphsNeedingClearBreak.Contains(i);
                    }
                    else if (floatingZones.LastSpacerParagraphIndexBelow.TryGetValue(i, out int spacerEnd) &&
                             spacerEnd > i)
                    {
                        insertAfterParaIdx = spacerEnd + 1;
                    }
                }

                bool needsGrouping = config.GroupFigureWithCaption &&
                                     hasCaption &&
                                     !isAlreadyGrouped &&
                                     canBeGrouped &&
                                     !isManualCaption &&
                                     !needsSeqCacheSync;

                bool willBeGrouped = isAlreadyGrouped ||
                                     (config.GroupFigureWithCaption && config.AutoFixGroupFigureWithCaption && canBeGrouped);

                bool singleFloatConvertsToInline = config.PreventBehindTextOverlap &&
                                                   config.AutoFixBehindTextOverlap &&
                                                   prot.FloatingAnchorCount == 1 &&
                                                   (prot.HasFrontNoWrapDrawing ||
                                                    prot.HasBehindDocDrawing ||
                                                    prot.HasTopBottomWrapDrawing ||
                                                    prot.HasSideWrapFloatingDrawing);

                bool needsAlign = isFloatingOnly
                    ? (captionStyle is not null && !string.Equals(captionStyle.Justification, config.Alignment, StringComparison.OrdinalIgnoreCase))
                    : (!string.Equals(st.Justification, config.Alignment, StringComparison.OrdinalIgnoreCase) ||
                       (captionStyle is not null && !string.Equals(captionStyle.Justification, config.Alignment, StringComparison.OrdinalIgnoreCase)));
                bool needsKeepNext = !willBeGrouped &&
                                     config.RequireKeepWithNext &&
                                     hasCaption &&
                                     (hasEmptyGapToCaption ||
                                      (captionAbove
                                          ? (captionStyle is not null && !captionStyle.KeepNext)
                                          : ((!isFloatingOnly || singleFloatConvertsToInline) && !st.KeepNext)));

                result.Figures.Add(new FigureContext
                {
                    Entry = entry,
                    FigureParagraph = p,
                    CaptionParagraph = captionPara,
                    FigureStyle = st,
                    CaptionStyle = captionStyle,
                    NeedsAlignmentFix = needsAlign,
                    NeedsKeepNextFix = needsKeepNext,
                    NeedsWrapTopAndBottomFix = needsWrapTopAndBottom,
                    NeedsInlineExactLineSpacingFix = needsInlineExactFix,
                    NeedsSideWrapClearBreakBeforeCaption = needsSideWrapClearBreak,
                    NeedsExistingSeqCacheSync = needsSeqCacheSync,
                    IsFloatingOnlyFigure = isFloatingOnly,
                    IsAlreadyGrouped = isAlreadyGrouped,
                    CanBeGrouped = canBeGrouped,
                    NeedsGroupingWithExistingCaption = needsGrouping,
                    InsertCaptionAfterParagraphIndex = insertAfterParaIdx,
                    DrawingSubIndex = subIdx,
                    TotalFiguresInParagraph = qualEls.Count
                });

                figureByBookmark[bmName] = entry;
                if (!string.IsNullOrEmpty(oldLabel))
                {
                    var normOld = NormalizeNumberKey(oldLabel);
                    if (!string.IsNullOrEmpty(normOld) && !figureByNormalizedOldNum.ContainsKey(normOld))
                        figureByNormalizedOldNum[normOld] = entry;
                }
                var normNew = NormalizeNumberKey(expectedLabel);
                if (!string.IsNullOrEmpty(normNew))
                {
                    figureByNormalizedOldNum.TryAdd(normNew, entry);
                }
            }
        }

        // Fallback sequential lookup ("図1" -> 1st figure, "図2" -> 2nd figure) if exact old label wasn't recorded
        var figuresByOrdinal = result.Figures.Select(f => f.Entry).ToList();

        // Second pass: scan body paragraphs (excluding captions & TOC) for cross-references
        for (int i = 0; i < bodyParagraphs.Count; i++)
        {
            if (captionParagraphIndices.Contains(i)) continue;
            if (protections[i].HasTocField || protections[i].HasMath) continue;

            var p = bodyParagraphs[i];
            var fields = FieldBuilder.ParseFields(p);
            var excerpt = OpenXmlHelpers.GetTruncatedExcerpt(p);

            // Check existing REF fields
            var refFields = fields.Where(f => f.FieldType == ParsedFieldType.Ref).ToList();
            foreach (var rf in refFields)
            {
                var targetBm = rf.TargetIdentifier;
                if (string.IsNullOrEmpty(targetBm) || !figureByBookmark.TryGetValue(targetBm, out var targetFig))
                {
                    if (!string.IsNullOrEmpty(targetBm) && existingBookmarks.ContainsKey(targetBm))
                        continue; // Points to a non-figure bookmark (e.g. table/heading), valid.

                    result.CrossRefIssues.Add(new CrossRefIssue
                    {
                        ParagraphIndex = i + 1,
                        Paragraph = p,
                        IsBroken = true,
                        IsExistingField = true,
                        MatchedText = rf.CachedResult,
                        ExistingBookmark = targetBm,
                        ExcerptText = excerpt
                    });
                    continue;
                }

                targetFig.ReferenceCount++;
                var cachedNorm = NormalizeLabelForCompare(rf.CachedResult);
                var expectedNorm = NormalizeLabelForCompare(targetFig.NewLabel);
                if (!string.Equals(cachedNorm, expectedNorm, StringComparison.Ordinal) ||
                    rf.CachedResult.Contains("エラー!", StringComparison.Ordinal))
                {
                    result.CrossRefIssues.Add(new CrossRefIssue
                    {
                        ParagraphIndex = i + 1,
                        Paragraph = p,
                        IsBroken = false,
                        IsExistingField = true,
                        MatchedText = rf.CachedResult,
                        ExistingBookmark = targetBm,
                        TargetFigure = targetFig,
                        ExpectedDisplayText = targetFig.NewLabel,
                        ExcerptText = excerpt
                    });
                }
            }

            // Check plain-text manual figure references (outside field code/result runs)
            var plainTextOutsideFields = GetPlainTextOutsideFields(p);
            foreach (Match m in ManualRefRegex.Matches(plainTextOutsideFields))
            {
                var fullMatch = m.Groups["full"].Value;
                var numKey = NormalizeNumberKey(m.Groups["num"].Value);

                FigureMapEntry? target = null;
                if (figureByNormalizedOldNum.TryGetValue(numKey, out var exact))
                {
                    target = exact;
                }
                else if (!numKey.Contains('-') && !numKey.Contains('.') &&
                         int.TryParse(numKey, out var ord) && ord >= 1 && ord <= figuresByOrdinal.Count)
                {
                    target = figuresByOrdinal[ord - 1];
                }

                if (target is null)
                {
                    result.CrossRefIssues.Add(new CrossRefIssue
                    {
                        ParagraphIndex = i + 1,
                        Paragraph = p,
                        IsBroken = true,
                        IsExistingField = false,
                        MatchedText = fullMatch,
                        ExcerptText = excerpt
                    });
                }
                else
                {
                    target.ReferenceCount++;
                    result.CrossRefIssues.Add(new CrossRefIssue
                    {
                        ParagraphIndex = i + 1,
                        Paragraph = p,
                        IsBroken = false,
                        IsExistingField = false,
                        MatchedText = fullMatch,
                        TargetFigure = target,
                        ExpectedDisplayText = target.NewLabel,
                        ExcerptText = excerpt
                    });
                }
            }
        }

        foreach (var fig in result.Figures)
        {
            if (fig.Entry.ReferenceCount == 0)
            {
                result.UnreferencedFigures.Add(fig.Entry);
            }
        }

        return result;
    }

    private static string NormalizeNumberKey(string raw)
    {
        var norm = OpenXmlHelpers.NormalizeDigits(raw);
        var m = Regex.Match(norm, @"([0-9]+(?:[\-\.][0-9]+)?)");
        return m.Success ? m.Groups[1].Value.Replace('.', '-') : "";
    }

    private static string NormalizeLabelForCompare(string s) =>
        Regex.Replace(OpenXmlHelpers.NormalizeDigits(s).Trim(), @"\s+", " ");

    private static string GetPlainTextOutsideFields(Paragraph p)
    {
        var sb = new System.Text.StringBuilder();
        int fieldDepth = 0;
        foreach (var child in p.ChildElements)
        {
            if (child is SimpleField) continue;
            if (child is Run run)
            {
                var fc = run.GetFirstChild<FieldChar>();
                if (fc?.FieldCharType?.Value == FieldCharValues.Begin)
                {
                    fieldDepth++;
                    continue;
                }
                if (fc?.FieldCharType?.Value == FieldCharValues.End)
                {
                    if (fieldDepth > 0) fieldDepth--;
                    continue;
                }
                if (fieldDepth == 0)
                {
                    foreach (var t in run.Elements<Text>())
                    {
                        sb.Append(t.Text);
                    }
                }
            }
        }
        return sb.ToString();
    }
}
