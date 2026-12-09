using System.Globalization;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxLinter.Core.Models;

namespace DocxLinter.Core.Engine;

public sealed class TableContext
{
    public int TableIndex { get; init; }
    public Table TableElement { get; init; } = null!;
    public FigureMapEntry Entry { get; init; } = new();
    public Paragraph? CaptionParagraph { get; init; }
    public EffectiveParagraphStyle? CaptionStyle { get; init; }
    public int AnchorParagraphIndex { get; init; }
    public bool NeedsHeaderRowRepeat { get; set; }
    public bool NeedsCantSplit { get; set; }
    public bool NeedsAlignmentFix { get; set; }
    public bool NeedsCaptionKeepNext { get; set; }
    public bool NeedsExistingSeqCacheSync { get; set; }
    public bool NeedsRowHeightUnclipForDrawing { get; set; }
    public bool NeedsCellFloatingWrapFix { get; set; }
}

public sealed class TableAndCrossRefResolution
{
    public List<TableContext> Tables { get; } = [];
    public List<CrossRefIssue> CrossRefIssues { get; } = [];
    public List<FigureMapEntry> UnreferencedTables { get; } = [];
}

public sealed class TableAndCrossRefResolver
{
    private static readonly Regex ManualTableCaptionRegex = new(
        @"^\s*(?<prefix>表|Table)\s*(?<num>[0-9０-９]+(?:[\-\.－．][0-9０-９]+)?)(?:[\s　:：・]+(?<title>.*))?$",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private static readonly Regex ManualTableRefRegex = new(
        @"(?<full>(?<prefix>表|Table)\s*(?<num>[0-9０-９]+(?:[\-\.－．][0-9０-９]+)?))",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private static readonly Regex HeadingManualNumRegex = new(
        @"^\s*(?:第\s*(?<ch>[0-9０-９]+)\s*章|(?<ch2>[0-9０-９]+)(?:\.[0-9０-９]+)*[\.\s　])",
        RegexOptions.Compiled);

    public TableAndCrossRefResolution Resolve(
        Body body,
        IReadOnlyList<Paragraph> bodyParagraphs,
        IReadOnlyList<EffectiveParagraphStyle> bodyStyles,
        IReadOnlyList<ParagraphProtectionInfo> protections,
        TablesRuleConfig config,
        NumberingResolver numbering)
    {
        var result = new TableAndCrossRefResolution();
        if (!config.Enabled) return result;

        var paraToIndex = new Dictionary<Paragraph, int>(bodyParagraphs.Count);
        var existingBookmarks = new Dictionary<string, Paragraph>(StringComparer.Ordinal);
        for (int i = 0; i < bodyParagraphs.Count; i++)
        {
            var p = bodyParagraphs[i];
            paraToIndex[p] = i;
            foreach (var bs in p.Descendants<BookmarkStart>())
            {
                var name = bs.Name?.Value;
                if (!string.IsNullOrEmpty(name))
                    existingBookmarks[name] = p;
            }
        }

        int currentChapter = 0;
        int seqInChapterOrDoc = 0;
        int tableIndex = 0;
        int nextRefSeq = 1;
        int lastTopParagraphIndex = 1;
        bool captionAbove = config.CaptionPosition.Equals("Above", StringComparison.OrdinalIgnoreCase);

        var captionParagraphIndices = new HashSet<int>();
        var tableByNormalizedOldNum = new Dictionary<string, FigureMapEntry>(StringComparer.OrdinalIgnoreCase);
        var tableByBookmark = new Dictionary<string, FigureMapEntry>(StringComparer.Ordinal);

        numbering.ResetCounters();

        foreach (var child in body.ChildElements)
        {
            if (child is Paragraph topP && paraToIndex.TryGetValue(topP, out var pIdx))
            {
                lastTopParagraphIndex = pIdx + 1;
                var st = bodyStyles[pIdx];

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
                        var hText = OpenXmlHelpers.GetParagraphPlainText(topP);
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
                continue;
            }

            if (child is not Table tbl) continue;
            var rows = tbl.Elements<TableRow>().ToList();
            if (rows.Count == 0) continue;

            tableIndex++;
            seqInChapterOrDoc++;
            int chapDisplay = currentChapter > 0 ? currentChapter : 1;
            string expectedLabel = config.IncludeChapterNumber
                ? $"{config.LabelPrefix}{chapDisplay}{config.ChapterSeparator}{seqInChapterOrDoc}"
                : $"{config.LabelPrefix}{seqInChapterOrDoc}";

            Paragraph? adjacent = captionAbove ? tbl.PreviousSibling<Paragraph>() : tbl.NextSibling<Paragraph>();
            Paragraph? captionPara = null;
            EffectiveParagraphStyle? captionStyle = null;
            int? captionParaIdx = null;
            bool hasCaption = false;
            bool isManualCaption = false;
            bool needsSeqCacheSync = false;
            string? oldLabel = null;
            string captionTitle = "";
            string? existingBmName = null;

            if (adjacent is not null && paraToIndex.TryGetValue(adjacent, out var adjIdx))
            {
                var candStyle = bodyStyles[adjIdx];
                var candFields = FieldBuilder.ParseFields(adjacent);
                var candText = OpenXmlHelpers.GetParagraphPlainText(adjacent).Trim();

                bool hasSeq = candFields.Any(f =>
                    f.FieldType == ParsedFieldType.Seq &&
                    (f.TargetIdentifier?.Equals("表", StringComparison.OrdinalIgnoreCase) == true ||
                     f.TargetIdentifier?.Equals("Table", StringComparison.OrdinalIgnoreCase) == true));
                bool isCaptionStyle = candStyle.CanonicalStyleKey.Equals("Caption", StringComparison.OrdinalIgnoreCase) ||
                                      string.Equals(candStyle.StyleId, config.CaptionStyleId, StringComparison.OrdinalIgnoreCase);
                var m = ManualTableCaptionRegex.Match(candText);

                if (hasSeq || (isCaptionStyle && !string.IsNullOrWhiteSpace(candText) && m.Success) ||
                    (m.Success && candText.Length <= 100 && !candText.Contains("を参照")))
                {
                    hasCaption = true;
                    isManualCaption = !hasSeq;
                    captionPara = adjacent;
                    captionStyle = candStyle;
                    captionParaIdx = adjIdx + 1;
                    captionParagraphIndices.Add(adjIdx);

                    if (m.Success)
                    {
                        oldLabel = m.Groups["prefix"].Value + OpenXmlHelpers.NormalizeDigits(m.Groups["num"].Value);
                        captionTitle = m.Groups["title"].Value.Trim();
                    }
                    else
                    {
                        captionTitle = candText;
                    }

                    existingBmName = adjacent.Descendants<BookmarkStart>()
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
            }

            string bmName = existingBmName ?? $"_RefDocxLinterTbl{nextRefSeq++:D4}";
            while (existingBmName is null && existingBookmarks.ContainsKey(bmName))
            {
                bmName = $"_RefDocxLinterTbl{nextRefSeq++:D4}";
            }

            // Layout checks
            bool needsHeader = config.RequireRepeatHeaderRow &&
                               rows.Count >= config.MinRowsForHeaderRepeat &&
                               !(rows[0].TableRowProperties?.Elements<TableHeader>().Any() ?? false);

            bool needsCantSplit = config.PreventRowSplitAcrossPages &&
                                  rows.Any(r => !(r.TableRowProperties?.Elements<CantSplit>().Any() ?? false));

            var currentTblJust = tbl.GetFirstChild<TableProperties>()?.TableJustification?.Val?.Value;
            string currentAlign = currentTblJust == TableRowAlignmentValues.Center ? "Center"
                : currentTblJust == TableRowAlignmentValues.Right ? "Right" : "Left";
            bool needsAlign = config.EnforceTableAlignment &&
                              !string.Equals(currentAlign, config.Alignment, StringComparison.OrdinalIgnoreCase);

            bool needsKeepNext = config.RequireKeepCaptionWithTable && captionAbove &&
                                 captionStyle is not null && !captionStyle.KeepNext;

            bool needsRowHeightUnclip = false;
            bool needsCellFloatingWrap = false;
            if (config.FixFixedRowHeightWithDrawings)
            {
                foreach (var row in rows)
                {
                    double maxRowDrawingPt = 0;
                    foreach (var cellPara in row.Descendants<Paragraph>())
                    {
                        ParagraphProtectionInfo cellProt = paraToIndex.TryGetValue(cellPara, out var cpIdx)
                            ? protections[cpIdx]
                            : OpenXmlHelpers.AnalyzeProtection(cellPara);
                        if (cellProt.HasDrawing && !cellProt.IsFullPageBackgroundDrawing)
                        {
                            maxRowDrawingPt = Math.Max(maxRowDrawingPt, cellProt.MaxImageHeightPt);
                            if (cellProt.HasBehindTextOrNoWrapDrawing)
                            {
                                needsCellFloatingWrap = true;
                            }
                        }
                    }

                    if (maxRowDrawingPt > 0 &&
                        row.TableRowProperties?.GetFirstChild<TableRowHeight>() is { } trh &&
                        trh.HeightType?.Value == HeightRuleValues.Exact &&
                        trh.Val?.Value is uint hTwips &&
                        OpenXmlHelpers.PointsToTwips(maxRowDrawingPt) + 80 > (int)hTwips)
                    {
                        needsRowHeightUnclip = true;
                    }
                }
            }

            var entry = new FigureMapEntry
            {
                FigureParagraphIndex = captionParaIdx ?? lastTopParagraphIndex,
                CaptionParagraphIndex = captionParaIdx,
                OldLabel = oldLabel,
                NewLabel = expectedLabel,
                BookmarkName = bmName,
                CaptionTitle = string.IsNullOrWhiteSpace(captionTitle) ? "[タイトルを入力]" : captionTitle,
                HasCaption = hasCaption,
                IsManualCaption = isManualCaption,
                ChapterNumber = chapDisplay.ToString(CultureInfo.InvariantCulture),
                SequenceInChapterOrDoc = seqInChapterOrDoc
            };

            result.Tables.Add(new TableContext
            {
                TableIndex = tableIndex,
                TableElement = tbl,
                Entry = entry,
                CaptionParagraph = captionPara,
                CaptionStyle = captionStyle,
                AnchorParagraphIndex = captionParaIdx ?? lastTopParagraphIndex,
                NeedsHeaderRowRepeat = needsHeader,
                NeedsCantSplit = needsCantSplit,
                NeedsAlignmentFix = needsAlign,
                NeedsCaptionKeepNext = needsKeepNext,
                NeedsExistingSeqCacheSync = needsSeqCacheSync,
                NeedsRowHeightUnclipForDrawing = needsRowHeightUnclip,
                NeedsCellFloatingWrapFix = needsCellFloatingWrap
            });

            tableByBookmark[bmName] = entry;
            if (!string.IsNullOrEmpty(oldLabel))
            {
                var normOld = NormalizeNumberKey(oldLabel);
                if (!string.IsNullOrEmpty(normOld) && !tableByNormalizedOldNum.ContainsKey(normOld))
                    tableByNormalizedOldNum[normOld] = entry;
            }
            var normNew = NormalizeNumberKey(expectedLabel);
            if (!string.IsNullOrEmpty(normNew))
            {
                tableByNormalizedOldNum.TryAdd(normNew, entry);
            }
        }

        var tablesByOrdinal = result.Tables.Select(t => t.Entry).ToList();

        // Scan body paragraphs for cross-references to tables
        for (int i = 0; i < bodyParagraphs.Count; i++)
        {
            if (captionParagraphIndices.Contains(i)) continue;
            if (protections[i].HasTocField || protections[i].HasMath) continue;

            var p = bodyParagraphs[i];
            var fields = FieldBuilder.ParseFields(p);
            var excerpt = OpenXmlHelpers.GetTruncatedExcerpt(p);

            foreach (var rf in fields.Where(f => f.FieldType == ParsedFieldType.Ref))
            {
                var targetBm = rf.TargetIdentifier;
                if (string.IsNullOrEmpty(targetBm) || !tableByBookmark.TryGetValue(targetBm, out var targetTbl))
                    continue;

                targetTbl.ReferenceCount++;
                var cachedNorm = NormalizeLabelForCompare(rf.CachedResult);
                var expectedNorm = NormalizeLabelForCompare(targetTbl.NewLabel);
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
                        TargetFigure = targetTbl,
                        ExpectedDisplayText = targetTbl.NewLabel,
                        ExcerptText = excerpt
                    });
                }
            }

            var plainOutside = GetPlainTextOutsideFields(p);
            foreach (Match m in ManualTableRefRegex.Matches(plainOutside))
            {
                var fullMatch = m.Groups["full"].Value;
                var numKey = NormalizeNumberKey(m.Groups["num"].Value);

                FigureMapEntry? target = null;
                if (tableByNormalizedOldNum.TryGetValue(numKey, out var exact))
                {
                    target = exact;
                }
                else if (!numKey.Contains('-') && !numKey.Contains('.') &&
                         int.TryParse(numKey, out var ord) && ord >= 1 && ord <= tablesByOrdinal.Count)
                {
                    target = tablesByOrdinal[ord - 1];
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

        foreach (var tbl in result.Tables)
        {
            if (tbl.Entry.ReferenceCount == 0)
            {
                result.UnreferencedTables.Add(tbl.Entry);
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
}
