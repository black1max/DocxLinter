using System.Globalization;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxLinter.Core.Models;

namespace DocxLinter.Core.Engine;

public sealed class DocumentWriter
{
    private static readonly Regex ManualHeadingPrefixRegex = new(
        @"^\s*(?:第\s*[0-9０-９]+\s*章\s*|[0-9０-９]+(?:\.[0-9０-９]+)*\.?[\s　]+)",
        RegexOptions.Compiled);

    public WriteResult Write(
        string sourcePath,
        AnalysisResult analysis,
        LinterProfile profile,
        OutputOptions options)
    {
        var outputPath = ResolveOutputPath(sourcePath, options);
        var outDir = Path.GetDirectoryName(outputPath);
        if (!string.IsNullOrWhiteSpace(outDir))
            Directory.CreateDirectory(outDir);

        byte[] sourceBytes;
        using (var fs = new FileStream(sourcePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
        using (var msRead = new MemoryStream())
        {
            fs.CopyTo(msRead);
            sourceBytes = msRead.ToArray();
        }

        using var workStream = new MemoryStream();
        workStream.Write(sourceBytes, 0, sourceBytes.Length);
        workStream.Position = 0;

        var appliedFixes = new List<AppliedFixRecord>();
        bool fieldsModified = false;
        List<string> errorMessages;

        using (var doc = WordprocessingDocument.Open(workStream, true))
        {
            var mainPart = doc.MainDocumentPart
                ?? throw new InvalidDataException("MainDocumentPart が見つかりません。");

            if (options.Mode == OutputMode.CommentsOnly)
            {
                var selectedForComments = analysis.Diagnostics
                    .Where(d => d.IsSelected || !d.CanAutoFix)
                    .ToList();
                ApplyCommentsOnly(mainPart, selectedForComments, options.AuthorName, appliedFixes);
            }
            else
            {
                bool track = options.Mode == OutputMode.TrackChanges;
                var selected = analysis.Diagnostics
                    .Where(d => d.IsSelected && d.CanAutoFix && d.Fix is not null)
                    .ToList();

                fieldsModified = ApplyFixes(doc, mainPart, selected, profile, track, options.AuthorName, appliedFixes);
                if (fieldsModified)
                {
                    SettingsHelper.EnableUpdateFieldsOnOpen(mainPart);
                }
            }

            mainPart.Document?.Save();

            var validator = new OpenXmlValidator(FileFormatVersions.Office2019);
            errorMessages = validator.Validate(doc)
                .Select(e => $"{e.ErrorType}: {e.Description} ({e.Path?.XPath})")
                .ToList();
        }

        using (var outFs = new FileStream(outputPath, FileMode.Create, FileAccess.Write, FileShare.None))
        {
            workStream.Position = 0;
            workStream.CopyTo(outFs);
        }

        string? auditPath = null;
        if (options.WriteAuditLog)
        {
            auditPath = Path.ChangeExtension(outputPath, null) + "_audit.json";
            var audit = new AuditLogRecord
            {
                TimestampUtc = DateTimeOffset.UtcNow,
                SourceFileName = Path.GetFileName(sourcePath),
                OutputFileName = Path.GetFileName(outputPath),
                ProfileName = profile.ProfileName,
                OutputMode = options.Mode.ToString(),
                AppliedFixCount = appliedFixes.Count,
                ValidationErrorCount = errorMessages.Count,
                AppliedFixes = appliedFixes,
                FigureNumberMappings = analysis.FigureMappings,
                TableNumberMappings = analysis.TableMappings
            };
            var json = System.Text.Json.JsonSerializer.Serialize(audit, new System.Text.Json.JsonSerializerOptions
            {
                PropertyNamingPolicy = System.Text.Json.JsonNamingPolicy.CamelCase,
                WriteIndented = true
            });
            File.WriteAllText(auditPath, json);
        }

        return new WriteResult
        {
            OutputPath = outputPath,
            AuditLogPath = auditPath,
            AppliedCount = appliedFixes.Count,
            ValidationErrorCount = errorMessages.Count,
            ValidationErrors = errorMessages
        };
    }

    private static string ResolveOutputPath(string sourcePath, OutputOptions options)
    {
        if (!string.IsNullOrWhiteSpace(options.OutputPath))
            return options.OutputPath;

        var dir = Path.GetDirectoryName(sourcePath) ?? ".";
        var name = Path.GetFileNameWithoutExtension(sourcePath);
        var suffix = options.Mode switch
        {
            OutputMode.Clean => "_cleaned.docx",
            OutputMode.TrackChanges => "_tracked.docx",
            OutputMode.CommentsOnly => "_commented.docx",
            _ => "_out.docx"
        };
        return Path.Combine(dir, name + suffix);
    }

    private static bool ApplyFixes(
        WordprocessingDocument doc,
        MainDocumentPart mainPart,
        List<DiagnosticItem> selected,
        LinterProfile profile,
        bool trackChanges,
        string author,
        List<AppliedFixRecord> appliedFixes)
    {
        var body = mainPart.Document?.Body;
        if (body is null) return false;

        // 0. Metadata & document-wide security scrubbing before indexing paragraphs
        foreach (var diag in selected.Where(d => d.PartLocation == "Metadata"))
        {
            switch (diag.Fix!.Kind)
            {
                case FixKind.ScrubDocumentMetadata:
                    ApplyScrubDocumentMetadata(doc);
                    RecordFix(appliedFixes, diag);
                    break;
                case FixKind.RemoveExistingComments:
                    ApplyRemoveExistingComments(mainPart, body);
                    RecordFix(appliedFixes, diag);
                    break;
                case FixKind.AcceptExistingRevisions:
                    if (!trackChanges)
                    {
                        ApplyAcceptExistingRevisions(body);
                        RecordFix(appliedFixes, diag);
                    }
                    break;
            }
        }

        var bodyParagraphs = body.Descendants<Paragraph>().ToList();
        var bodyTables = body.Elements<Table>().Where(t => t.Elements<TableRow>().Any()).ToList();
        var numbering = new NumberingResolver(mainPart);
        var styleResolver = new StyleHierarchyResolver(mainPart, numbering);
        var revIdCounter = FindMaxRevisionId(mainPart) + 1;
        var revDate = DateTime.UtcNow;
        bool fieldsModified = false;

        // Track bookmark IDs
        int nextBookmarkId = body.Descendants<BookmarkStart>()
            .Select(b => int.TryParse(b.Id?.Value, out var id) ? id : 0)
            .DefaultIfEmpty(0)
            .Max() + 1;

        // 1. Style-level fixes first
        foreach (var diag in selected.Where(d => d.PartLocation == "Style"))
        {
            if (ApplyStyleFix(mainPart, styleResolver, diag.Fix!, bodyParagraphs))
            {
                appliedFixes.Add(new AppliedFixRecord
                {
                    RuleId = diag.RuleId,
                    ParagraphIndex = 0,
                    PartLocation = "Style",
                    Message = diag.Message
                });
            }
        }

        // 2. Non-structural paragraph & table fixes
        var delayedRemovals = new List<(Paragraph Para, int SpacingAfterTwips, DiagnosticItem Diag)>();
        var delayedSplits = new List<(Paragraph Para, DiagnosticItem Diag)>();
        var delayedCaptionInserts = new List<(Paragraph FigPara, DiagnosticItem Diag)>();
        var delayedTableCaptionInserts = new List<(Table Tbl, DiagnosticItem Diag)>();

        foreach (var diag in selected.Where(d => d.PartLocation is not "Style" and not "Metadata"))
        {
            var fix = diag.Fix!;

            if (fix.Kind == FixKind.InsertMissingTableCaption)
            {
                int tblIdx = fix.IntParam1 ?? 0;
                if (tblIdx >= 1 && tblIdx <= bodyTables.Count)
                {
                    delayedTableCaptionInserts.Add((bodyTables[tblIdx - 1], diag));
                    fieldsModified = true;
                }
                continue;
            }

            if (fix.Kind == FixKind.ConfigureTableLayoutAndHeader)
            {
                int tblIdx = fix.IntParam1 ?? 0;
                if (tblIdx >= 1 && tblIdx <= bodyTables.Count)
                {
                    var tbl = bodyTables[tblIdx - 1];
                    Paragraph? capP = fix.IntParam2 is int cp && cp > 0 && cp <= bodyParagraphs.Count
                        ? bodyParagraphs[cp - 1]
                        : null;
                    ApplyTableLayoutAndHeader(tbl, capP, profile.Rules.Tables, fix.StringParam1 ?? "Center");
                    RecordFix(appliedFixes, diag);
                }
                continue;
            }

            if (diag.ParagraphIndex <= 0 || diag.ParagraphIndex > bodyParagraphs.Count) continue;
            var p = bodyParagraphs[diag.ParagraphIndex - 1];

            switch (fix.Kind)
            {
                case FixKind.RemoveExcessEmptyParagraph:
                    delayedRemovals.Add((p, fix.IntParam1 ?? 120, diag));
                    break;

                case FixKind.SplitSoftLineBreaks:
                    delayedSplits.Add((p, diag));
                    break;

                case FixKind.InsertMissingFigureCaption:
                    delayedCaptionInserts.Add((p, diag));
                    fieldsModified = true;
                    break;

                case FixKind.RemovePseudoIndentAndSetFirstLine:
                    ApplyRemovePseudoIndent(p, fix.IntParam1 ?? 100, styleResolver, trackChanges, author, ref revIdCounter, revDate);
                    RecordFix(appliedFixes, diag);
                    break;

                case FixKind.NormalizeIndentUnits:
                    ApplyNormalizeIndentUnits(p, fix.IntParam1 ?? 0, fix.IntParam2 ?? 0, styleResolver, trackChanges, author, ref revIdCounter, revDate);
                    RecordFix(appliedFixes, diag);
                    break;

                case FixKind.AlignHangingIndent:
                    ApplyAlignHangingIndent(p, fix.IntParam1 ?? 420, fix.IntParam2 ?? 210, trackChanges, author, ref revIdCounter, revDate);
                    RecordFix(appliedFixes, diag);
                    break;

                case FixKind.RemoveRightIndent:
                    ApplyRemoveRightIndent(p, trackChanges, author, ref revIdCounter, revDate);
                    RecordFix(appliedFixes, diag);
                    break;

                case FixKind.StripDirectFormattingOverride:
                    ApplyStripDirectOverrides(p, fix.BoolParam1, trackChanges, author, ref revIdCounter, revDate);
                    RecordFix(appliedFixes, diag);
                    break;

                case FixKind.AssignHeadingStyle:
                case FixKind.AdjustHeadingLevel:
                {
                    var targetHeadingId = fix.TargetStyleId ?? "Heading1";
                    if (fix.IntParam1 is int lvl && lvl is >= 1 and <= 6)
                    {
                        EnsureHeadingStyleExists(mainPart, targetHeadingId, lvl);
                    }
                    ApplyStyleChange(p, targetHeadingId, true, trackChanges, author, ref revIdCounter, revDate);
                    RecordFix(appliedFixes, diag);
                    break;
                }

                case FixKind.ApplyHierarchicalBodyStyleAndIndent:
                    ApplyHierarchicalBody(
                        mainPart, p, fix.BoolParam1, fix.TargetStyleId,
                        fix.IntParam1 ?? 0, fix.IntParam2 ?? 100, fix.IntParam3 ?? 1,
                        styleResolver, trackChanges, author, ref revIdCounter, revDate);
                    RecordFix(appliedFixes, diag);
                    break;

                case FixKind.RemoveDuplicateManualHeadingNumber:
                    ApplyRemoveManualHeadingPrefix(p, trackChanges, author, ref revIdCounter, revDate);
                    RecordFix(appliedFixes, diag);
                    break;

                case FixKind.UnifyBulletList:
                    ApplyUnifyBulletList(p, fix.IntParam1 ?? 1, fix.IntParam2 ?? 420, fix.IntParam3 ?? 210, trackChanges, author, ref revIdCounter, revDate);
                    RecordFix(appliedFixes, diag);
                    break;

                case FixKind.ConvertManualCaptionToField:
                    EnsureCaptionStyleExists(mainPart, profile.Rules.Figures.CaptionStyleId);
                    ConvertParagraphToFieldCaption(
                        p, profile.Rules.Figures, fix.StringParam1 ?? "図 1", fix.StringParam2 ?? "_RefDocxLinter0001",
                        fix.StringParam3 ?? "", ref nextBookmarkId, trackChanges, author, ref revIdCounter, revDate);
                    fieldsModified = true;
                    RecordFix(appliedFixes, diag);
                    break;

                case FixKind.UpdateOrLinkCrossReference:
                    ApplyCrossReferenceFix(
                        p, fix.StringParam1 ?? "", fix.StringParam2 ?? "", fix.StringParam3 ?? "",
                        fix.BoolParam1, trackChanges, author, ref revIdCounter, revDate);
                    fieldsModified = true;
                    RecordFix(appliedFixes, diag);
                    break;

                case FixKind.AlignAndKeepFigureWithCaption:
                    ApplyFigureAlignAndKeep(
                        p, fix.IntParam1 is int capIdx && capIdx > 0 && capIdx <= bodyParagraphs.Count ? bodyParagraphs[capIdx - 1] : null,
                        profile.Rules.Figures, fix.StringParam1 ?? "Center", fix.BoolParam1,
                        trackChanges, author, ref revIdCounter, revDate);
                    RecordFix(appliedFixes, diag);
                    break;

                case FixKind.ConvertManualTableCaptionToField:
                    EnsureCaptionStyleExists(mainPart, profile.Rules.Tables.CaptionStyleId);
                    ConvertParagraphToTableFieldCaption(
                        p, profile.Rules.Tables, fix.StringParam1 ?? "表 1", fix.StringParam2 ?? "_RefDocxLinterTbl0001",
                        fix.StringParam3 ?? "", ref nextBookmarkId, trackChanges, author, ref revIdCounter, revDate);
                    fieldsModified = true;
                    RecordFix(appliedFixes, diag);
                    break;

                case FixKind.NormalizePunctuation:
                    ApplyTextTransformOutsideFields(
                        p,
                        t => TextNormalizer.NormalizePunctuation(t, fix.StringParam1 ?? "、", fix.StringParam2 ?? "。"),
                        trackChanges, author, ref revIdCounter, revDate);
                    RecordFix(appliedFixes, diag);
                    break;

                case FixKind.NormalizeCharacterWidth:
                    ApplyTextTransformOutsideFields(
                        p,
                        t => TextNormalizer.NormalizeWidth(t, (fix.IntParam1 ?? 1) != 0, (fix.IntParam2 ?? 1) != 0),
                        trackChanges, author, ref revIdCounter, revDate);
                    RecordFix(appliedFixes, diag);
                    break;

                case FixKind.TrimTrailingSpaces:
                    ApplyTrimTrailingSpaces(p, trackChanges, author, ref revIdCounter, revDate);
                    RecordFix(appliedFixes, diag);
                    break;

                case FixKind.RemoveHiddenText:
                    ApplyRemoveHiddenText(p, trackChanges, author, ref revIdCounter, revDate);
                    RecordFix(appliedFixes, diag);
                    break;
            }
        }

        // 3. Structural insertions (FIG-01 & TBL-01)
        foreach (var (figPara, diag) in delayedCaptionInserts)
        {
            var fix = diag.Fix!;
            EnsureCaptionStyleExists(mainPart, profile.Rules.Figures.CaptionStyleId);
            var capPara = BuildNewCaptionParagraph(
                profile.Rules.Figures,
                fix.StringParam1 ?? "図 1",
                fix.StringParam2 ?? "_RefDocxLinter0001",
                fix.StringParam3 ?? "[タイトルを入力]",
                ref nextBookmarkId,
                trackChanges,
                author,
                ref revIdCounter,
                revDate);

            if (profile.Rules.Figures.CaptionPosition.Equals("Above", StringComparison.OrdinalIgnoreCase))
            {
                figPara.InsertBeforeSelf(capPara);
            }
            else
            {
                figPara.InsertAfterSelf(capPara);
            }
            RecordFix(appliedFixes, diag);
        }

        foreach (var (tbl, diag) in delayedTableCaptionInserts)
        {
            var fix = diag.Fix!;
            EnsureCaptionStyleExists(mainPart, profile.Rules.Tables.CaptionStyleId);
            var capPara = BuildNewTableCaptionParagraph(
                profile.Rules.Tables,
                fix.StringParam1 ?? "表 1",
                fix.StringParam2 ?? "_RefDocxLinterTbl0001",
                fix.StringParam3 ?? "[タイトルを入力]",
                ref nextBookmarkId,
                trackChanges,
                author,
                ref revIdCounter,
                revDate);

            if (profile.Rules.Tables.CaptionPosition.Equals("Above", StringComparison.OrdinalIgnoreCase))
            {
                tbl.InsertBeforeSelf(capPara);
            }
            else
            {
                tbl.InsertAfterSelf(capPara);
            }
            RecordFix(appliedFixes, diag);
        }

        // 4. Paragraph splits (PAR-02)
        foreach (var (p, diag) in delayedSplits)
        {
            SplitParagraphAtSoftBreaks(p);
            RecordFix(appliedFixes, diag);
        }

        // 5. Empty paragraph removals (PAR-01)
        foreach (var (emptyPara, spacingAfter, diag) in delayedRemovals)
        {
            var prevContent = emptyPara.PreviousSibling<Paragraph>();
            if (prevContent is not null && !OpenXmlHelpers.IsEmptyParagraph(prevContent))
            {
                var pPr = EnsurePPr(prevContent);
                var oldPPr = trackChanges ? SnapshotPPr(pPr) : null;
                pPr.SpacingBetweenLines ??= new SpacingBetweenLines();
                if (string.IsNullOrEmpty(pPr.SpacingBetweenLines.After?.Value))
                {
                    pPr.SpacingBetweenLines.After = spacingAfter.ToString(CultureInfo.InvariantCulture);
                    if (trackChanges && oldPPr is not null)
                    {
                        SetPPrChange(pPr, oldPPr, author, ref revIdCounter, revDate);
                    }
                }
            }

            if (trackChanges)
            {
                var pPr = EnsurePPr(emptyPara);
                pPr.ParagraphMarkRunProperties ??= new ParagraphMarkRunProperties();
                pPr.ParagraphMarkRunProperties.Deleted = new Deleted
                {
                    Id = (revIdCounter++).ToString(CultureInfo.InvariantCulture),
                    Author = author,
                    Date = revDate
                };
            }
            else
            {
                emptyPara.Remove();
            }
            RecordFix(appliedFixes, diag);
        }

        return fieldsModified;
    }

    private static bool ApplyStyleFix(
        MainDocumentPart mainPart,
        StyleHierarchyResolver styleResolver,
        FixDescriptor fix,
        List<Paragraph> bodyParagraphs)
    {
        var styles = mainPart.StyleDefinitionsPart?.Styles;
        if (styles is null) return false;

        switch (fix.Kind)
        {
            case FixKind.ConsolidateDuplicateStyles:
            {
                var dupIds = (fix.StringParam1 ?? "").Split('|', StringSplitOptions.RemoveEmptyEntries);
                var dupSet = new HashSet<string>(dupIds, StringComparer.OrdinalIgnoreCase);

                foreach (var p in bodyParagraphs)
                {
                    var sid = p.ParagraphProperties?.ParagraphStyleId?.Val?.Value;
                    if (!string.IsNullOrEmpty(sid) && dupSet.Contains(sid))
                    {
                        var canonical = sid.Contains("Heading", StringComparison.OrdinalIgnoreCase) || sid.Contains("見出し")
                            ? styleResolver.ResolveTargetStyleId("Heading1")
                            : styleResolver.ResolveTargetStyleId("Normal");
                        EnsurePPr(p).ParagraphStyleId = new ParagraphStyleId { Val = canonical };
                    }
                }

                foreach (var st in styles.Elements<Style>().Where(s => s.StyleId?.Value != null && dupSet.Contains(s.StyleId.Value)).ToList())
                {
                    st.Remove();
                }
                return true;
            }

            case FixKind.SyncStyleWithTemplate:
            {
                var tpl = fix.StyleSnapshot;
                if (tpl is null || string.IsNullOrEmpty(fix.TargetStyleId)) return false;
                var style = styles.Elements<Style>().FirstOrDefault(s =>
                    string.Equals(s.StyleId?.Value, fix.TargetStyleId, StringComparison.OrdinalIgnoreCase));
                if (style is null)
                {
                    if (!tpl.CreateIfMissing) return false;
                    style = new Style
                    {
                        Type = StyleValues.Paragraph,
                        StyleId = fix.TargetStyleId,
                        StyleName = new StyleName { Val = fix.TargetStyleId },
                        BasedOn = new BasedOn { Val = "Normal" },
                        PrimaryStyle = new PrimaryStyle()
                    };
                    styles.AppendChild(style);
                }

                style.StyleParagraphProperties ??= new StyleParagraphProperties();
                var spp = style.StyleParagraphProperties;

                if (tpl.KeepNext == true)
                {
                    spp.KeepNext = new KeepNext();
                }

                if (tpl.SpacingBeforeTwips.HasValue || tpl.SpacingAfterTwips.HasValue)
                {
                    spp.SpacingBetweenLines ??= new SpacingBetweenLines();
                    if (tpl.SpacingBeforeTwips.HasValue)
                        spp.SpacingBetweenLines.Before = tpl.SpacingBeforeTwips.Value.ToString(CultureInfo.InvariantCulture);
                    if (tpl.SpacingAfterTwips.HasValue)
                        spp.SpacingBetweenLines.After = tpl.SpacingAfterTwips.Value.ToString(CultureInfo.InvariantCulture);
                }

                if (tpl.FirstLineChars.HasValue || tpl.LeftChars.HasValue || tpl.HangingTwips.HasValue || tpl.LeftTwips.HasValue || tpl.FirstLineTwips.HasValue)
                {
                    spp.Indentation ??= new Indentation();
                    if (tpl.LeftChars.HasValue) spp.Indentation.LeftChars = tpl.LeftChars.Value;
                    if (tpl.LeftTwips.HasValue) spp.Indentation.Left = tpl.LeftTwips.Value.ToString(CultureInfo.InvariantCulture);
                    if (tpl.FirstLineChars.HasValue)
                    {
                        spp.Indentation.FirstLineChars = tpl.FirstLineChars.Value;
                        spp.Indentation.Hanging = null;
                        spp.Indentation.HangingChars = null;
                    }
                    if (tpl.FirstLineTwips.HasValue && !tpl.HangingTwips.HasValue)
                    {
                        spp.Indentation.FirstLine = tpl.FirstLineTwips.Value.ToString(CultureInfo.InvariantCulture);
                    }
                    if (tpl.HangingTwips.HasValue)
                    {
                        spp.Indentation.Hanging = tpl.HangingTwips.Value.ToString(CultureInfo.InvariantCulture);
                        spp.Indentation.FirstLine = null;
                        spp.Indentation.FirstLineChars = null;
                    }
                }

                if (!string.IsNullOrEmpty(tpl.Justification))
                {
                    spp.Justification = new Justification { Val = OpenXmlHelpers.ParseJustification(tpl.Justification) };
                }

                if (tpl.OutlineLevel.HasValue)
                {
                    spp.OutlineLevel = new OutlineLevel { Val = tpl.OutlineLevel.Value };
                }

                if (tpl.FontSizePt.HasValue || tpl.IsBold.HasValue || !string.IsNullOrEmpty(tpl.EastAsiaFontName) || !string.IsNullOrEmpty(tpl.AsciiFontName) || !string.IsNullOrEmpty(tpl.FontName) || !string.IsNullOrEmpty(tpl.ColorHex))
                {
                    style.StyleRunProperties ??= new StyleRunProperties();
                    var srp = style.StyleRunProperties;

                    var ea = tpl.EastAsiaFontName ?? tpl.FontName;
                    var asc = tpl.AsciiFontName ?? tpl.FontName;
                    if (!string.IsNullOrEmpty(ea) || !string.IsNullOrEmpty(asc))
                    {
                        srp.RunFonts ??= new RunFonts();
                        if (!string.IsNullOrEmpty(ea)) srp.RunFonts.EastAsia = ea;
                        if (!string.IsNullOrEmpty(asc))
                        {
                            srp.RunFonts.Ascii = asc;
                            srp.RunFonts.HighAnsi = asc;
                        }
                    }

                    if (tpl.IsBold.HasValue)
                    {
                        srp.Bold = tpl.IsBold.Value ? new Bold() : new Bold { Val = false };
                    }

                    if (!string.IsNullOrEmpty(tpl.ColorHex))
                    {
                        srp.Color = new Color { Val = tpl.ColorHex };
                    }

                    if (tpl.FontSizePt.HasValue)
                    {
                        var hp = ((int)Math.Round(tpl.FontSizePt.Value * 2.0)).ToString(CultureInfo.InvariantCulture);
                        srp.FontSize = new FontSize { Val = hp };
                        srp.FontSizeComplexScript = new FontSizeComplexScript { Val = hp };
                    }
                }
                return true;
            }

            case FixKind.AddHeadingKeepNext:
            {
                var style = styles.Elements<Style>().FirstOrDefault(s =>
                    string.Equals(s.StyleId?.Value, fix.TargetStyleId, StringComparison.OrdinalIgnoreCase));
                if (style is null) return false;

                style.StyleParagraphProperties ??= new StyleParagraphProperties();
                style.StyleParagraphProperties.KeepNext = new KeepNext();
                return true;
            }
        }

        return false;
    }

    private static void ApplyRemovePseudoIndent(
        Paragraph p,
        int firstLineChars,
        StyleHierarchyResolver styleResolver,
        bool trackChanges,
        string author,
        ref int revId,
        DateTime revDate)
    {
        // Strip leading spaces/tabs from first run(s)
        foreach (var run in p.Elements<Run>().ToList())
        {
            if (run.Elements<TabChar>().Any() && !run.Elements<Text>().Any())
            {
                if (trackChanges)
                {
                    var del = new DeletedRun(new Run(new DeletedText("\t") { Space = SpaceProcessingModeValues.Preserve }))
                    {
                        Id = (revId++).ToString(CultureInfo.InvariantCulture),
                        Author = author,
                        Date = revDate
                    };
                    run.InsertBeforeSelf(del);
                }
                run.Remove();
                continue;
            }

            var firstText = run.Elements<Text>().FirstOrDefault(t => !string.IsNullOrEmpty(t.Text));
            if (firstText is null) continue;

            int wsCount = 0;
            while (wsCount < firstText.Text.Length && (firstText.Text[wsCount] == '　' || firstText.Text[wsCount] == ' ' || firstText.Text[wsCount] == '\t'))
            {
                wsCount++;
            }

            if (wsCount > 0)
            {
                string removed = firstText.Text[..wsCount];
                string remaining = firstText.Text[wsCount..];
                firstText.Text = remaining;
                firstText.Space = SpaceProcessingModeValues.Preserve;

                if (trackChanges)
                {
                    var del = new DeletedRun(new Run(new DeletedText(removed) { Space = SpaceProcessingModeValues.Preserve }))
                    {
                        Id = (revId++).ToString(CultureInfo.InvariantCulture),
                        Author = author,
                        Date = revDate
                    };
                    run.InsertBeforeSelf(del);
                }

                if (string.IsNullOrEmpty(remaining) && run.ChildElements.Count == 1)
                {
                    run.Remove();
                }
                break;
            }
            break;
        }

        if (firstLineChars > 0)
        {
            var pPr = EnsurePPr(p);
            var oldPPr = trackChanges ? SnapshotPPr(pPr) : null;
            var styleEff = styleResolver.ResolveStyleOnly(pPr.ParagraphStyleId?.Val?.Value);
            pPr.Indentation ??= new Indentation();
            pPr.Indentation.Hanging = null;
            pPr.Indentation.HangingChars = null;
            pPr.Indentation.FirstLineChars = firstLineChars;
            pPr.Indentation.FirstLine = OpenXmlHelpers.CharsToTwips(firstLineChars, styleEff.FontSizePt).ToString(CultureInfo.InvariantCulture);

            if (trackChanges && oldPPr is not null)
                SetPPrChange(pPr, oldPPr, author, ref revId, revDate);
        }
    }

    private static void ApplyNormalizeIndentUnits(
        Paragraph p,
        int snappedFirstLineChars,
        int snappedLeftChars,
        StyleHierarchyResolver styleResolver,
        bool trackChanges,
        string author,
        ref int revId,
        DateTime revDate)
    {
        var pPr = EnsurePPr(p);
        var oldPPr = trackChanges ? SnapshotPPr(pPr) : null;
        var eff = styleResolver.ResolveStyleOnly(pPr.ParagraphStyleId?.Val?.Value);

        pPr.Indentation ??= new Indentation();
        if (snappedFirstLineChars > 0)
        {
            pPr.Indentation.Hanging = null;
            pPr.Indentation.HangingChars = null;
            pPr.Indentation.FirstLineChars = snappedFirstLineChars;
            pPr.Indentation.FirstLine = OpenXmlHelpers.CharsToTwips(snappedFirstLineChars, eff.FontSizePt).ToString(CultureInfo.InvariantCulture);
        }
        if (snappedLeftChars > 0)
        {
            pPr.Indentation.LeftChars = snappedLeftChars;
            pPr.Indentation.Left = OpenXmlHelpers.CharsToTwips(snappedLeftChars, eff.FontSizePt).ToString(CultureInfo.InvariantCulture);
        }

        if (trackChanges && oldPPr is not null)
            SetPPrChange(pPr, oldPPr, author, ref revId, revDate);
    }

    private static void ApplyAlignHangingIndent(
        Paragraph p,
        int leftTwips,
        int hangingTwips,
        bool trackChanges,
        string author,
        ref int revId,
        DateTime revDate)
    {
        var pPr = EnsurePPr(p);
        var oldPPr = trackChanges ? SnapshotPPr(pPr) : null;

        pPr.Indentation ??= new Indentation();
        pPr.Indentation.FirstLine = null;
        pPr.Indentation.FirstLineChars = null;
        pPr.Indentation.Left = leftTwips.ToString(CultureInfo.InvariantCulture);
        pPr.Indentation.Hanging = hangingTwips.ToString(CultureInfo.InvariantCulture);

        pPr.Tabs = new Tabs(new TabStop { Val = TabStopValues.Left, Position = leftTwips });

        if (trackChanges && oldPPr is not null)
            SetPPrChange(pPr, oldPPr, author, ref revId, revDate);
    }

    private static void ApplyRemoveRightIndent(
        Paragraph p,
        bool trackChanges,
        string author,
        ref int revId,
        DateTime revDate)
    {
        var pPr = EnsurePPr(p);
        var oldPPr = trackChanges ? SnapshotPPr(pPr) : null;

        if (pPr.Indentation is not null)
        {
            pPr.Indentation.Right = "0";
            pPr.Indentation.RightChars = 0;
        }

        if (trackChanges && oldPPr is not null)
            SetPPrChange(pPr, oldPPr, author, ref revId, revDate);
    }

    private static void ApplyStripDirectOverrides(
        Paragraph p,
        bool stripRunFontOverrides,
        bool trackChanges,
        string author,
        ref int revId,
        DateTime revDate)
    {
        var pPr = EnsurePPr(p);
        var oldPPr = trackChanges ? SnapshotPPr(pPr) : null;

        pPr.Indentation = null;
        pPr.SpacingBetweenLines = null;

        if (stripRunFontOverrides)
        {
            foreach (var r in p.Elements<Run>())
            {
                if (r.RunProperties is not null)
                {
                    r.RunProperties.FontSize = null;
                    r.RunProperties.FontSizeComplexScript = null;
                    r.RunProperties.RunFonts = null;
                    r.RunProperties.Bold = null;
                    r.RunProperties.Color = null;
                    if (!r.RunProperties.HasChildren) r.RunProperties = null;
                }
            }
        }

        if (trackChanges && oldPPr is not null)
            SetPPrChange(pPr, oldPPr, author, ref revId, revDate);
    }

    private static void ApplyStyleChange(
        Paragraph p,
        string targetStyleId,
        bool stripDirectFont,
        bool trackChanges,
        string author,
        ref int revId,
        DateTime revDate)
    {
        var pPr = EnsurePPr(p);
        var oldPPr = trackChanges ? SnapshotPPr(pPr) : null;

        pPr.ParagraphStyleId = new ParagraphStyleId { Val = targetStyleId };
        if (stripDirectFont)
        {
            foreach (var r in p.Elements<Run>())
            {
                if (r.RunProperties is not null)
                {
                    r.RunProperties.Bold = null;
                    r.RunProperties.FontSize = null;
                    r.RunProperties.FontSizeComplexScript = null;
                    if (!r.RunProperties.HasChildren) r.RunProperties = null;
                }
            }
        }

        if (trackChanges && oldPPr is not null)
            SetPPrChange(pPr, oldPPr, author, ref revId, revDate);
    }

    private static void ApplyRemoveManualHeadingPrefix(
        Paragraph p,
        bool trackChanges,
        string author,
        ref int revId,
        DateTime revDate)
    {
        var firstRun = p.Elements<Run>().FirstOrDefault(r => r.Elements<Text>().Any(t => !string.IsNullOrEmpty(t.Text)));
        var firstText = firstRun?.Elements<Text>().FirstOrDefault(t => !string.IsNullOrEmpty(t.Text));
        if (firstRun is null || firstText is null) return;

        var m = ManualHeadingPrefixRegex.Match(firstText.Text);
        if (!m.Success) return;

        string removed = m.Value;
        firstText.Text = firstText.Text[removed.Length..];
        firstText.Space = SpaceProcessingModeValues.Preserve;

        if (trackChanges)
        {
            var del = new DeletedRun(new Run(new DeletedText(removed) { Space = SpaceProcessingModeValues.Preserve }))
            {
                Id = (revId++).ToString(CultureInfo.InvariantCulture),
                Author = author,
                Date = revDate
            };
            firstRun.InsertBeforeSelf(del);
        }
    }

    private static void ApplyUnifyBulletList(
        Paragraph p,
        int targetNumId,
        int leftTwips,
        int hangingTwips,
        bool trackChanges,
        string author,
        ref int revId,
        DateTime revDate)
    {
        var pPr = EnsurePPr(p);
        var oldPPr = trackChanges ? SnapshotPPr(pPr) : null;

        pPr.NumberingProperties ??= new NumberingProperties();
        pPr.NumberingProperties.NumberingId = new NumberingId { Val = targetNumId };
        pPr.NumberingProperties.NumberingLevelReference ??= new NumberingLevelReference { Val = 0 };

        pPr.Indentation = new Indentation
        {
            Left = leftTwips.ToString(CultureInfo.InvariantCulture),
            Hanging = hangingTwips.ToString(CultureInfo.InvariantCulture)
        };

        if (trackChanges && oldPPr is not null)
            SetPPrChange(pPr, oldPPr, author, ref revId, revDate);
    }

    private static void EnsureCaptionStyleExists(MainDocumentPart mainPart, string captionStyleId)
    {
        var stylesPart = mainPart.StyleDefinitionsPart ?? mainPart.AddNewPart<StyleDefinitionsPart>();
        stylesPart.Styles ??= new Styles();

        bool exists = stylesPart.Styles.Elements<Style>().Any(s =>
            string.Equals(s.StyleId?.Value, captionStyleId, StringComparison.OrdinalIgnoreCase));
        if (exists) return;

        stylesPart.Styles.AppendChild(new Style
        {
            Type = StyleValues.Paragraph,
            StyleId = captionStyleId,
            StyleName = new StyleName { Val = "caption" },
            BasedOn = new BasedOn { Val = "Normal" },
            StyleParagraphProperties = new StyleParagraphProperties
            {
                SpacingBetweenLines = new SpacingBetweenLines { Before = "80", After = "120" }
            },
            StyleRunProperties = new StyleRunProperties
            {
                FontSize = new FontSize { Val = "19" }, // 9.5pt
                FontSizeComplexScript = new FontSizeComplexScript { Val = "19" }
            }
        });
    }

    private static void EnsureHeadingStyleExists(MainDocumentPart mainPart, string styleId, int level)
    {
        var stylesPart = mainPart.StyleDefinitionsPart ?? mainPart.AddNewPart<StyleDefinitionsPart>();
        stylesPart.Styles ??= new Styles();

        bool exists = stylesPart.Styles.Elements<Style>().Any(s =>
            string.Equals(s.StyleId?.Value, styleId, StringComparison.OrdinalIgnoreCase));
        if (exists) return;

        int halfPoints = level switch
        {
            1 => 32, // 16pt
            2 => 26, // 13pt
            3 => 23, // 11.5pt
            _ => 21  // 10.5pt
        };

        stylesPart.Styles.AppendChild(new Style
        {
            Type = StyleValues.Paragraph,
            StyleId = styleId,
            StyleName = new StyleName { Val = $"heading {level}" },
            BasedOn = new BasedOn { Val = "Normal" },
            PrimaryStyle = new PrimaryStyle(),
            StyleParagraphProperties = new StyleParagraphProperties
            {
                KeepNext = new KeepNext(),
                OutlineLevel = new OutlineLevel { Val = Math.Clamp(level - 1, 0, 8) }
            },
            StyleRunProperties = new StyleRunProperties
            {
                Bold = new Bold(),
                FontSize = new FontSize { Val = halfPoints.ToString(CultureInfo.InvariantCulture) },
                FontSizeComplexScript = new FontSizeComplexScript { Val = halfPoints.ToString(CultureInfo.InvariantCulture) }
            }
        });
    }

    private static void EnsureBodyLevelStyleExists(
        MainDocumentPart mainPart,
        string styleId,
        int level,
        int leftChars,
        int firstLineChars,
        double fontSizePt)
    {
        var stylesPart = mainPart.StyleDefinitionsPart ?? mainPart.AddNewPart<StyleDefinitionsPart>();
        stylesPart.Styles ??= new Styles();

        bool exists = stylesPart.Styles.Elements<Style>().Any(s =>
            string.Equals(s.StyleId?.Value, styleId, StringComparison.OrdinalIgnoreCase));
        if (exists) return;

        var ind = new Indentation
        {
            LeftChars = leftChars,
            Left = OpenXmlHelpers.CharsToTwips(leftChars, fontSizePt).ToString(CultureInfo.InvariantCulture)
        };
        if (firstLineChars > 0)
        {
            ind.FirstLineChars = firstLineChars;
            ind.FirstLine = OpenXmlHelpers.CharsToTwips(firstLineChars, fontSizePt).ToString(CultureInfo.InvariantCulture);
        }

        stylesPart.Styles.AppendChild(new Style
        {
            Type = StyleValues.Paragraph,
            StyleId = styleId,
            StyleName = new StyleName { Val = $"Body Level {level}" },
            BasedOn = new BasedOn { Val = "Normal" },
            PrimaryStyle = new PrimaryStyle(),
            StyleParagraphProperties = new StyleParagraphProperties
            {
                Indentation = ind
            }
        });
    }

    private static void ApplyHierarchicalBody(
        MainDocumentPart mainPart,
        Paragraph p,
        bool useDedicatedStyle,
        string? targetStyleId,
        int leftChars,
        int firstLineChars,
        int level,
        StyleHierarchyResolver styleResolver,
        bool trackChanges,
        string author,
        ref int revId,
        DateTime revDate)
    {
        var pPr = EnsurePPr(p);
        var oldPPr = trackChanges ? SnapshotPPr(pPr) : null;
        var eff = styleResolver.ResolveStyleOnly(pPr.ParagraphStyleId?.Val?.Value);

        if (useDedicatedStyle && !string.IsNullOrEmpty(targetStyleId))
        {
            EnsureBodyLevelStyleExists(mainPart, targetStyleId, level, leftChars, firstLineChars, eff.FontSizePt);
            pPr.ParagraphStyleId = new ParagraphStyleId { Val = targetStyleId };
            pPr.Indentation = null;
        }
        else
        {
            pPr.Indentation ??= new Indentation();
            pPr.Indentation.Hanging = null;
            pPr.Indentation.HangingChars = null;
            pPr.Indentation.LeftChars = leftChars;
            pPr.Indentation.Left = OpenXmlHelpers.CharsToTwips(leftChars, eff.FontSizePt).ToString(CultureInfo.InvariantCulture);
            if (firstLineChars > 0)
            {
                pPr.Indentation.FirstLineChars = firstLineChars;
                pPr.Indentation.FirstLine = OpenXmlHelpers.CharsToTwips(firstLineChars, eff.FontSizePt).ToString(CultureInfo.InvariantCulture);
            }
            else
            {
                pPr.Indentation.FirstLine = "0";
                pPr.Indentation.FirstLineChars = 0;
            }
        }

        if (trackChanges && oldPPr is not null)
        {
            SetPPrChange(pPr, oldPPr, author, ref revId, revDate);
        }
    }

    private static Paragraph BuildNewCaptionParagraph(
        FiguresRuleConfig cfg,
        string expectedLabel,
        string bookmarkName,
        string titleText,
        ref int nextBookmarkId,
        bool trackChanges,
        string author,
        ref int revId,
        DateTime revDate)
    {
        var p = new Paragraph();
        p.ParagraphProperties = new ParagraphProperties
        {
            ParagraphStyleId = new ParagraphStyleId { Val = cfg.CaptionStyleId },
            Justification = new Justification { Val = OpenXmlHelpers.ParseJustification(cfg.Alignment) }
        };

        if (cfg.CaptionPosition.Equals("Above", StringComparison.OrdinalIgnoreCase) && cfg.RequireKeepWithNext)
        {
            p.ParagraphProperties.KeepNext = new KeepNext();
        }

        if (trackChanges)
        {
            p.ParagraphProperties.ParagraphMarkRunProperties = new ParagraphMarkRunProperties
            {
                Inserted = new Inserted
                {
                    Id = (revId++).ToString(CultureInfo.InvariantCulture),
                    Author = author,
                    Date = revDate
                }
            };
        }

        var contentElements = BuildCaptionContentElements(cfg, expectedLabel, bookmarkName, titleText, ref nextBookmarkId);
        if (trackChanges)
        {
            // Place BookmarkStart / BookmarkEnd outside or wrap Runs inside InsertedRun
            var ins = new InsertedRun
            {
                Id = (revId++).ToString(CultureInfo.InvariantCulture),
                Author = author,
                Date = revDate
            };
            foreach (var el in contentElements)
            {
                if (el is Run r) ins.AppendChild(r);
                else p.AppendChild(el);
            }
            // Re-build cleanly: BookmarkStart -> InsertedRun(runs) -> BookmarkEnd? Actually OpenXML allows BookmarkStart inside Body/Paragraph & InsertedRun
            p.RemoveAllChildren<BookmarkStart>();
            p.RemoveAllChildren<BookmarkEnd>();
            var bmStart = contentElements.OfType<BookmarkStart>().FirstOrDefault();
            var bmEnd = contentElements.OfType<BookmarkEnd>().FirstOrDefault();
            if (bmStart is not null) p.AppendChild(bmStart);
            p.AppendChild(ins);
            if (bmEnd is not null) p.AppendChild(bmEnd);
        }
        else
        {
            foreach (var el in contentElements) p.AppendChild(el);
        }

        return p;
    }

    private static void ConvertParagraphToFieldCaption(
        Paragraph p,
        FiguresRuleConfig cfg,
        string expectedLabel,
        string bookmarkName,
        string titleText,
        ref int nextBookmarkId,
        bool trackChanges,
        string author,
        ref int revId,
        DateTime revDate)
    {
        var oldText = OpenXmlHelpers.GetParagraphPlainText(p);
        var pPr = EnsurePPr(p);
        var oldPPr = trackChanges ? SnapshotPPr(pPr) : null;
        pPr.ParagraphStyleId = new ParagraphStyleId { Val = cfg.CaptionStyleId };
        pPr.Justification = new Justification { Val = OpenXmlHelpers.ParseJustification(cfg.Alignment) };
        if (trackChanges && oldPPr is not null)
            SetPPrChange(pPr, oldPPr, author, ref revId, revDate);

        // Remove old content
        foreach (var child in p.ChildElements.Where(c => c is not ParagraphProperties).ToList())
        {
            child.Remove();
        }

        if (trackChanges && !string.IsNullOrEmpty(oldText))
        {
            p.AppendChild(new DeletedRun(new Run(new DeletedText(oldText) { Space = SpaceProcessingModeValues.Preserve }))
            {
                Id = (revId++).ToString(CultureInfo.InvariantCulture),
                Author = author,
                Date = revDate
            });
        }

        var elements = BuildCaptionContentElements(cfg, expectedLabel, bookmarkName, titleText, ref nextBookmarkId);
        if (trackChanges)
        {
            var bmStart = elements.OfType<BookmarkStart>().FirstOrDefault();
            var bmEnd = elements.OfType<BookmarkEnd>().FirstOrDefault();
            var ins = new InsertedRun
            {
                Id = (revId++).ToString(CultureInfo.InvariantCulture),
                Author = author,
                Date = revDate
            };
            foreach (var el in elements.OfType<Run>()) ins.AppendChild(el);
            if (bmStart is not null) p.AppendChild(bmStart);
            p.AppendChild(ins);
            if (bmEnd is not null) p.AppendChild(bmEnd);
        }
        else
        {
            foreach (var el in elements) p.AppendChild(el);
        }
    }

    private static List<OpenXmlElement> BuildCaptionContentElements(
        FiguresRuleConfig cfg,
        string expectedLabel,
        string bookmarkName,
        string titleText,
        ref int nextBookmarkId)
    {
        var elements = new List<OpenXmlElement>();
        string bmId = (nextBookmarkId++).ToString(CultureInfo.InvariantCulture);

        elements.Add(new BookmarkStart { Name = bookmarkName, Id = bmId });
        elements.Add(new Run(new Text(cfg.LabelPrefix) { Space = SpaceProcessingModeValues.Preserve }));

        if (cfg.IncludeChapterNumber)
        {
            // Extract chapter & seq from expectedLabel if formatted like "図 1-2"
            string chapCache = "1";
            string seqCache = "1";
            var parts = expectedLabel[cfg.LabelPrefix.Length..].Split(cfg.ChapterSeparator);
            if (parts.Length >= 2)
            {
                chapCache = parts[0].Trim();
                seqCache = parts[1].Trim();
            }

            elements.AddRange(FieldBuilder.CreateComplexFieldRuns($"STYLEREF {cfg.ChapterHeadingLevel} \\s", chapCache));
            elements.Add(new Run(new Text(cfg.ChapterSeparator) { Space = SpaceProcessingModeValues.Preserve }));
            elements.AddRange(FieldBuilder.CreateComplexFieldRuns($"SEQ 図 \\* ARABIC \\s {cfg.ChapterHeadingLevel}", seqCache));
        }
        else
        {
            string seqCache = expectedLabel[cfg.LabelPrefix.Length..].Trim();
            elements.AddRange(FieldBuilder.CreateComplexFieldRuns("SEQ 図 \\* ARABIC", seqCache));
        }

        elements.Add(new BookmarkEnd { Id = bmId });
        if (!string.IsNullOrWhiteSpace(titleText))
        {
            elements.Add(new Run(new Text($" {titleText.Trim()}") { Space = SpaceProcessingModeValues.Preserve }));
        }

        return elements;
    }

    private static void ApplyCrossReferenceFix(
        Paragraph p,
        string matchedText,
        string bookmarkName,
        string expectedDisplayText,
        bool isExistingField,
        bool trackChanges,
        string author,
        ref int revId,
        DateTime revDate)
    {
        if (isExistingField)
        {
            var fields = FieldBuilder.ParseFields(p)
                .Where(f => f.FieldType == ParsedFieldType.Ref &&
                            string.Equals(f.TargetIdentifier, bookmarkName, StringComparison.Ordinal))
                .ToList();
            foreach (var f in fields)
            {
                FieldBuilder.UpdateComplexFieldCachedText(f, expectedDisplayText);
            }
            return;
        }

        // Replace manual matchedText inside plain runs outside fields
        int fieldDepth = 0;
        foreach (var child in p.ChildElements.ToList())
        {
            if (child is not Run run) continue;
            var fc = run.GetFirstChild<FieldChar>();
            if (fc?.FieldCharType?.Value == FieldCharValues.Begin) { fieldDepth++; continue; }
            if (fc?.FieldCharType?.Value == FieldCharValues.End) { if (fieldDepth > 0) fieldDepth--; continue; }
            if (fieldDepth > 0) continue;

            var textEl = run.Elements<Text>().FirstOrDefault(t => t.Text.Contains(matchedText, StringComparison.Ordinal));
            if (textEl is null) continue;

            var idx = textEl.Text.IndexOf(matchedText, StringComparison.Ordinal);
            var before = textEl.Text[..idx];
            var after = textEl.Text[(idx + matchedText.Length)..];
            var rPr = run.RunProperties is not null ? (RunProperties)run.RunProperties.CloneNode(true) : null;

            var insertList = new List<OpenXmlElement>();
            if (!string.IsNullOrEmpty(before))
            {
                var rBefore = new Run();
                if (rPr is not null) rBefore.RunProperties = (RunProperties)rPr.CloneNode(true);
                rBefore.AppendChild(new Text(before) { Space = SpaceProcessingModeValues.Preserve });
                insertList.Add(rBefore);
            }

            if (trackChanges)
            {
                insertList.Add(new DeletedRun(new Run(new DeletedText(matchedText) { Space = SpaceProcessingModeValues.Preserve }))
                {
                    Id = (revId++).ToString(CultureInfo.InvariantCulture),
                    Author = author,
                    Date = revDate
                });
                var ins = new InsertedRun
                {
                    Id = (revId++).ToString(CultureInfo.InvariantCulture),
                    Author = author,
                    Date = revDate
                };
                foreach (var fr in FieldBuilder.CreateComplexFieldRuns($"REF {bookmarkName} \\h", expectedDisplayText, rPr))
                {
                    ins.AppendChild(fr);
                }
                insertList.Add(ins);
            }
            else
            {
                insertList.AddRange(FieldBuilder.CreateComplexFieldRuns($"REF {bookmarkName} \\h", expectedDisplayText, rPr));
            }

            if (!string.IsNullOrEmpty(after))
            {
                var rAfter = new Run();
                if (rPr is not null) rAfter.RunProperties = (RunProperties)rPr.CloneNode(true);
                rAfter.AppendChild(new Text(after) { Space = SpaceProcessingModeValues.Preserve });
                insertList.Add(rAfter);
            }

            foreach (var item in insertList)
            {
                run.InsertBeforeSelf(item);
            }
            run.Remove();
            break;
        }
    }

    private static void ApplyFigureAlignAndKeep(
        Paragraph figPara,
        Paragraph? captionPara,
        FiguresRuleConfig cfg,
        string alignment,
        bool requireKeepWithNext,
        bool trackChanges,
        string author,
        ref int revId,
        DateTime revDate)
    {
        var just = OpenXmlHelpers.ParseJustification(alignment);
        bool captionAbove = cfg.CaptionPosition.Equals("Above", StringComparison.OrdinalIgnoreCase);

        var figPPr = EnsurePPr(figPara);
        var oldFigPPr = trackChanges ? SnapshotPPr(figPPr) : null;
        figPPr.Justification = new Justification { Val = just };
        if (requireKeepWithNext && !captionAbove)
        {
            figPPr.KeepNext = new KeepNext();
        }
        if (trackChanges && oldFigPPr is not null)
            SetPPrChange(figPPr, oldFigPPr, author, ref revId, revDate);

        if (captionPara is not null)
        {
            var capPPr = EnsurePPr(captionPara);
            var oldCapPPr = trackChanges ? SnapshotPPr(capPPr) : null;
            capPPr.Justification = new Justification { Val = just };
            if (requireKeepWithNext && captionAbove)
            {
                capPPr.KeepNext = new KeepNext();
            }
            if (trackChanges && oldCapPPr is not null)
                SetPPrChange(capPPr, oldCapPPr, author, ref revId, revDate);
        }
    }

    private static void SplitParagraphAtSoftBreaks(Paragraph p)
    {
        var segments = new List<List<OpenXmlElement>> { new() };
        foreach (var child in p.ChildElements.Where(c => c is not ParagraphProperties).ToList())
        {
            if (child is Run r && r.Elements<Break>().Any(b => b.Type is null || b.Type.Value == BreakValues.TextWrapping))
            {
                var currentRun = new Run();
                if (r.RunProperties is not null)
                    currentRun.RunProperties = (RunProperties)r.RunProperties.CloneNode(true);

                foreach (var rc in r.ChildElements.ToList())
                {
                    if (rc is RunProperties) continue;
                    if (rc is Break b && (b.Type is null || b.Type.Value == BreakValues.TextWrapping))
                    {
                        if (currentRun.ChildElements.Any(c => c is not RunProperties))
                        {
                            segments[^1].Add(currentRun);
                            currentRun = new Run();
                            if (r.RunProperties is not null)
                                currentRun.RunProperties = (RunProperties)r.RunProperties.CloneNode(true);
                        }
                        segments.Add([]);
                    }
                    else
                    {
                        currentRun.AppendChild(rc.CloneNode(true));
                    }
                }
                if (currentRun.ChildElements.Any(c => c is not RunProperties))
                {
                    segments[^1].Add(currentRun);
                }
            }
            else
            {
                segments[^1].Add(child.CloneNode(true));
            }
        }

        if (segments.Count <= 1) return;

        foreach (var child in p.ChildElements.Where(c => c is not ParagraphProperties).ToList())
        {
            child.Remove();
        }
        foreach (var el in segments[0]) p.AppendChild(el);

        OpenXmlElement anchor = p;
        for (int i = 1; i < segments.Count; i++)
        {
            var newPara = new Paragraph();
            if (p.ParagraphProperties is not null)
                newPara.ParagraphProperties = (ParagraphProperties)p.ParagraphProperties.CloneNode(true);
            foreach (var el in segments[i]) newPara.AppendChild(el);
            anchor.InsertAfterSelf(newPara);
            anchor = newPara;
        }
    }

    private static void ApplyCommentsOnly(
        MainDocumentPart mainPart,
        List<DiagnosticItem> diagnostics,
        string author,
        List<AppliedFixRecord> appliedFixes)
    {
        var body = mainPart.Document?.Body;
        if (body is null || diagnostics.Count == 0) return;

        var commentsPart = mainPart.WordprocessingCommentsPart ?? mainPart.AddNewPart<WordprocessingCommentsPart>();
        commentsPart.Comments ??= new Comments();

        int nextCommentId = commentsPart.Comments.Elements<Comment>()
            .Select(c => int.TryParse(c.Id?.Value, out var id) ? id : 0)
            .DefaultIfEmpty(0)
            .Max() + 1;

        var bodyParagraphs = body.Descendants<Paragraph>().ToList();
        var now = DateTime.UtcNow;

        foreach (var diag in diagnostics)
        {
            if (diag.ParagraphIndex <= 0 || diag.ParagraphIndex > bodyParagraphs.Count) continue;
            var p = bodyParagraphs[diag.ParagraphIndex - 1];
            string cid = (nextCommentId++).ToString(CultureInfo.InvariantCulture);

            var commentText = $"[{diag.RuleId}] {diag.RuleName}\n{diag.Message}";
            if (diag.Comparisons.Count > 0)
            {
                commentText += "\n" + string.Join("\n", diag.Comparisons.Select(c =>
                    $"・{c.PropertyName}: {c.CurrentEffectiveValue} → {c.ExpectedOrFixedValue}"));
            }

            commentsPart.Comments.AppendChild(new Comment(
                new Paragraph(new Run(new Text(commentText) { Space = SpaceProcessingModeValues.Preserve })))
            {
                Id = cid,
                Author = author,
                Initials = "DL",
                Date = now
            });

            var start = new CommentRangeStart { Id = cid };
            var end = new CommentRangeEnd { Id = cid };
            var refRun = new Run(new CommentReference { Id = cid });

            var pPr = p.GetFirstChild<ParagraphProperties>();
            if (pPr is not null)
                pPr.InsertAfterSelf(start);
            else
                p.PrependChild(start);

            p.AppendChild(end);
            p.AppendChild(refRun);

            RecordFix(appliedFixes, diag);
        }

        commentsPart.Comments.Save();
    }

    private static ParagraphProperties EnsurePPr(Paragraph p)
    {
        if (p.ParagraphProperties is null)
        {
            p.ParagraphProperties = new ParagraphProperties();
        }
        return p.ParagraphProperties;
    }

    private static PreviousParagraphProperties SnapshotPPr(ParagraphProperties current)
    {
        var prev = new PreviousParagraphProperties();
        foreach (var child in current.ChildElements)
        {
            // OpenXML CT_PPrBase forbids rPr, sectPr, pPrChange
            if (child is ParagraphMarkRunProperties or SectionProperties or ParagraphPropertiesChange)
                continue;
            prev.AppendChild(child.CloneNode(true));
        }
        return prev;
    }

    private static void SetPPrChange(
        ParagraphProperties pPr,
        PreviousParagraphProperties prev,
        string author,
        ref int revId,
        DateTime revDate)
    {
        if (pPr.ParagraphPropertiesChange is not null) return; // keep earliest snapshot
        pPr.ParagraphPropertiesChange = new ParagraphPropertiesChange(prev)
        {
            Id = (revId++).ToString(CultureInfo.InvariantCulture),
            Author = author,
            Date = revDate
        };
    }

    private static int FindMaxRevisionId(MainDocumentPart mainPart)
    {
        int max = 0;
        if (mainPart.Document?.Body is null) return 0;

        foreach (var el in mainPart.Document.Body.Descendants())
        {
            string? idStr = el switch
            {
                InsertedRun ir => ir.Id?.Value,
                DeletedRun dr => dr.Id?.Value,
                ParagraphPropertiesChange pc => pc.Id?.Value,
                Inserted ins => ins.Id?.Value,
                Deleted del => del.Id?.Value,
                _ => null
            };
            if (int.TryParse(idStr, out var id) && id > max)
                max = id;
        }
        return max;
    }

    private static void ApplyScrubDocumentMetadata(WordprocessingDocument doc)
    {
        var pkg = doc.PackageProperties;
        pkg.Creator = "";
        pkg.LastModifiedBy = "";
        pkg.Subject = "";
        pkg.Keywords = "";
        pkg.Description = "";

        var ext = doc.ExtendedFilePropertiesPart?.Properties;
        if (ext is not null)
        {
            if (ext.Company is not null) ext.Company.Text = "";
            if (ext.Manager is not null) ext.Manager.Text = "";
        }
    }

    private static void ApplyRemoveExistingComments(MainDocumentPart mainPart, Body body)
    {
        foreach (var crs in body.Descendants<CommentRangeStart>().ToList()) crs.Remove();
        foreach (var cre in body.Descendants<CommentRangeEnd>().ToList()) cre.Remove();
        foreach (var cr in body.Descendants<CommentReference>().ToList())
        {
            var parentRun = cr.Parent as Run;
            cr.Remove();
            if (parentRun is not null && !parentRun.ChildElements.Any(c => c is not RunProperties))
                parentRun.Remove();
        }
        if (mainPart.WordprocessingCommentsPart is not null)
        {
            mainPart.DeletePart(mainPart.WordprocessingCommentsPart);
        }
    }

    private static void ApplyAcceptExistingRevisions(Body body)
    {
        foreach (var del in body.Descendants<DeletedRun>().ToList()) del.Remove();

        foreach (var ins in body.Descendants<InsertedRun>().ToList())
        {
            foreach (var child in ins.ChildElements.ToList())
            {
                child.Remove();
                ins.InsertBeforeSelf(child);
            }
            ins.Remove();
        }

        foreach (var p in body.Descendants<Paragraph>().ToList())
        {
            if (p.ParagraphProperties?.ParagraphMarkRunProperties?.Deleted is not null)
            {
                p.Remove();
                continue;
            }
            if (p.ParagraphProperties?.ParagraphMarkRunProperties?.Inserted is not null)
            {
                p.ParagraphProperties.ParagraphMarkRunProperties.Inserted = null;
            }
        }

        foreach (var ppc in body.Descendants<ParagraphPropertiesChange>().ToList()) ppc.Remove();
        foreach (var rpc in body.Descendants<RunPropertiesChange>().ToList()) rpc.Remove();
    }

    private static void ApplyRemoveHiddenText(
        Paragraph p,
        bool trackChanges,
        string author,
        ref int revId,
        DateTime revDate)
    {
        foreach (var run in p.Elements<Run>().ToList())
        {
            if (run.RunProperties?.Vanish is { } v && (v.Val is null || v.Val.Value))
            {
                if (trackChanges)
                {
                    var text = string.Concat(run.Elements<Text>().Select(t => t.Text));
                    if (!string.IsNullOrEmpty(text))
                    {
                        var delRun = new Run(new DeletedText(text) { Space = SpaceProcessingModeValues.Preserve });
                        run.InsertBeforeSelf(new DeletedRun(delRun)
                        {
                            Id = (revId++).ToString(CultureInfo.InvariantCulture),
                            Author = author,
                            Date = revDate
                        });
                    }
                }
                run.Remove();
            }
        }
    }

    private static void ApplyTextTransformOutsideFields(
        Paragraph p,
        Func<string, string> transform,
        bool trackChanges,
        string author,
        ref int revId,
        DateTime revDate)
    {
        int fieldDepth = 0;
        foreach (var child in p.ChildElements.ToList())
        {
            if (child is not Run run) continue;
            var fc = run.GetFirstChild<FieldChar>();
            if (fc?.FieldCharType?.Value == FieldCharValues.Begin) { fieldDepth++; continue; }
            if (fc?.FieldCharType?.Value == FieldCharValues.End) { if (fieldDepth > 0) fieldDepth--; continue; }
            if (fieldDepth > 0) continue;

            foreach (var t in run.Elements<Text>().ToList())
            {
                var updated = transform(t.Text);
                if (string.Equals(t.Text, updated, StringComparison.Ordinal)) continue;

                if (trackChanges)
                {
                    var rPrDel = run.RunProperties is not null ? (RunProperties)run.RunProperties.CloneNode(true) : null;
                    var rPrIns = run.RunProperties is not null ? (RunProperties)run.RunProperties.CloneNode(true) : null;
                    var delInner = new Run(new DeletedText(t.Text) { Space = SpaceProcessingModeValues.Preserve });
                    if (rPrDel is not null) delInner.RunProperties = rPrDel;
                    var insInner = new Run(new Text(updated) { Space = SpaceProcessingModeValues.Preserve });
                    if (rPrIns is not null) insInner.RunProperties = rPrIns;

                    run.InsertBeforeSelf(new DeletedRun(delInner)
                    {
                        Id = (revId++).ToString(CultureInfo.InvariantCulture),
                        Author = author,
                        Date = revDate
                    });
                    run.InsertBeforeSelf(new InsertedRun(insInner)
                    {
                        Id = (revId++).ToString(CultureInfo.InvariantCulture),
                        Author = author,
                        Date = revDate
                    });
                    run.Remove();
                    break;
                }
                else
                {
                    t.Text = updated;
                    t.Space = SpaceProcessingModeValues.Preserve;
                }
            }
        }
    }

    private static void ApplyTrimTrailingSpaces(
        Paragraph p,
        bool trackChanges,
        string author,
        ref int revId,
        DateTime revDate)
    {
        var lastRun = p.Elements<Run>().LastOrDefault(r => r.Elements<Text>().Any(t => !string.IsNullOrEmpty(t.Text)));
        var lastText = lastRun?.Elements<Text>().LastOrDefault(t => !string.IsNullOrEmpty(t.Text));
        if (lastRun is null || lastText is null) return;

        var trimmed = lastText.Text.TrimEnd(' ', '　');
        if (trimmed.Length == lastText.Text.Length) return;

        if (trackChanges)
        {
            var removed = lastText.Text[trimmed.Length..];
            lastText.Text = trimmed;
            lastText.Space = SpaceProcessingModeValues.Preserve;
            lastRun.InsertAfterSelf(new DeletedRun(new Run(new DeletedText(removed) { Space = SpaceProcessingModeValues.Preserve }))
            {
                Id = (revId++).ToString(CultureInfo.InvariantCulture),
                Author = author,
                Date = revDate
            });
        }
        else
        {
            lastText.Text = trimmed;
            lastText.Space = SpaceProcessingModeValues.Preserve;
        }
    }

    private static Paragraph BuildNewTableCaptionParagraph(
        TablesRuleConfig cfg,
        string expectedLabel,
        string bookmarkName,
        string titleText,
        ref int nextBookmarkId,
        bool trackChanges,
        string author,
        ref int revId,
        DateTime revDate)
    {
        var p = new Paragraph();
        p.ParagraphProperties = new ParagraphProperties
        {
            ParagraphStyleId = new ParagraphStyleId { Val = cfg.CaptionStyleId },
            Justification = new Justification { Val = OpenXmlHelpers.ParseJustification(cfg.Alignment) }
        };

        if (cfg.CaptionPosition.Equals("Above", StringComparison.OrdinalIgnoreCase) && cfg.RequireKeepCaptionWithTable)
        {
            p.ParagraphProperties.KeepNext = new KeepNext();
        }

        if (trackChanges)
        {
            p.ParagraphProperties.ParagraphMarkRunProperties = new ParagraphMarkRunProperties
            {
                Inserted = new Inserted
                {
                    Id = (revId++).ToString(CultureInfo.InvariantCulture),
                    Author = author,
                    Date = revDate
                }
            };
        }

        var contentElements = BuildTableCaptionContentElements(cfg, expectedLabel, bookmarkName, titleText, ref nextBookmarkId);
        if (trackChanges)
        {
            var bmStart = contentElements.OfType<BookmarkStart>().FirstOrDefault();
            var bmEnd = contentElements.OfType<BookmarkEnd>().FirstOrDefault();
            var ins = new InsertedRun
            {
                Id = (revId++).ToString(CultureInfo.InvariantCulture),
                Author = author,
                Date = revDate
            };
            foreach (var r in contentElements.OfType<Run>()) ins.AppendChild(r);
            if (bmStart is not null) p.AppendChild(bmStart);
            p.AppendChild(ins);
            if (bmEnd is not null) p.AppendChild(bmEnd);
        }
        else
        {
            foreach (var el in contentElements) p.AppendChild(el);
        }

        return p;
    }

    private static void ConvertParagraphToTableFieldCaption(
        Paragraph p,
        TablesRuleConfig cfg,
        string expectedLabel,
        string bookmarkName,
        string titleText,
        ref int nextBookmarkId,
        bool trackChanges,
        string author,
        ref int revId,
        DateTime revDate)
    {
        var oldText = OpenXmlHelpers.GetParagraphPlainText(p);
        var pPr = EnsurePPr(p);
        var oldPPr = trackChanges ? SnapshotPPr(pPr) : null;
        pPr.ParagraphStyleId = new ParagraphStyleId { Val = cfg.CaptionStyleId };
        pPr.Justification = new Justification { Val = OpenXmlHelpers.ParseJustification(cfg.Alignment) };
        if (cfg.CaptionPosition.Equals("Above", StringComparison.OrdinalIgnoreCase) && cfg.RequireKeepCaptionWithTable)
        {
            pPr.KeepNext = new KeepNext();
        }
        if (trackChanges && oldPPr is not null)
            SetPPrChange(pPr, oldPPr, author, ref revId, revDate);

        foreach (var child in p.ChildElements.Where(c => c is not ParagraphProperties).ToList())
            child.Remove();

        if (trackChanges && !string.IsNullOrEmpty(oldText))
        {
            p.AppendChild(new DeletedRun(new Run(new DeletedText(oldText) { Space = SpaceProcessingModeValues.Preserve }))
            {
                Id = (revId++).ToString(CultureInfo.InvariantCulture),
                Author = author,
                Date = revDate
            });
        }

        var elements = BuildTableCaptionContentElements(cfg, expectedLabel, bookmarkName, titleText, ref nextBookmarkId);
        if (trackChanges)
        {
            var bmStart = elements.OfType<BookmarkStart>().FirstOrDefault();
            var bmEnd = elements.OfType<BookmarkEnd>().FirstOrDefault();
            var ins = new InsertedRun
            {
                Id = (revId++).ToString(CultureInfo.InvariantCulture),
                Author = author,
                Date = revDate
            };
            foreach (var r in elements.OfType<Run>()) ins.AppendChild(r);
            if (bmStart is not null) p.AppendChild(bmStart);
            p.AppendChild(ins);
            if (bmEnd is not null) p.AppendChild(bmEnd);
        }
        else
        {
            foreach (var el in elements) p.AppendChild(el);
        }
    }

    private static List<OpenXmlElement> BuildTableCaptionContentElements(
        TablesRuleConfig cfg,
        string expectedLabel,
        string bookmarkName,
        string titleText,
        ref int nextBookmarkId)
    {
        var elements = new List<OpenXmlElement>();
        string bmId = (nextBookmarkId++).ToString(CultureInfo.InvariantCulture);

        elements.Add(new BookmarkStart { Name = bookmarkName, Id = bmId });
        elements.Add(new Run(new Text(cfg.LabelPrefix) { Space = SpaceProcessingModeValues.Preserve }));

        if (cfg.IncludeChapterNumber)
        {
            string chapCache = "1";
            string seqCache = "1";
            var parts = expectedLabel[cfg.LabelPrefix.Length..].Split(cfg.ChapterSeparator);
            if (parts.Length >= 2)
            {
                chapCache = parts[0].Trim();
                seqCache = parts[1].Trim();
            }

            elements.AddRange(FieldBuilder.CreateComplexFieldRuns($"STYLEREF {cfg.ChapterHeadingLevel} \\s", chapCache));
            elements.Add(new Run(new Text(cfg.ChapterSeparator) { Space = SpaceProcessingModeValues.Preserve }));
            elements.AddRange(FieldBuilder.CreateComplexFieldRuns($"SEQ 表 \\* ARABIC \\s {cfg.ChapterHeadingLevel}", seqCache));
        }
        else
        {
            string seqCache = expectedLabel[cfg.LabelPrefix.Length..].Trim();
            elements.AddRange(FieldBuilder.CreateComplexFieldRuns("SEQ 表 \\* ARABIC", seqCache));
        }

        elements.Add(new BookmarkEnd { Id = bmId });
        if (!string.IsNullOrWhiteSpace(titleText))
        {
            elements.Add(new Run(new Text($" {titleText.Trim()}") { Space = SpaceProcessingModeValues.Preserve }));
        }

        return elements;
    }

    private static void ApplyTableLayoutAndHeader(
        Table tbl,
        Paragraph? captionPara,
        TablesRuleConfig cfg,
        string alignment)
    {
        if (cfg.EnforceTableAlignment)
        {
            var tblPr = tbl.GetFirstChild<TableProperties>() ?? tbl.PrependChild(new TableProperties());
            tblPr.TableJustification = new TableJustification
            {
                Val = alignment.Trim().ToLowerInvariant() switch
                {
                    "center" => TableRowAlignmentValues.Center,
                    "right" => TableRowAlignmentValues.Right,
                    _ => TableRowAlignmentValues.Left
                }
            };
        }

        var rows = tbl.Elements<TableRow>().ToList();
        if (cfg.RequireRepeatHeaderRow && rows.Count >= cfg.MinRowsForHeaderRepeat)
        {
            var trPr = rows[0].TableRowProperties ?? rows[0].PrependChild(new TableRowProperties());
            if (!trPr.Elements<TableHeader>().Any())
                trPr.PrependChild(new TableHeader());
        }

        if (cfg.PreventRowSplitAcrossPages)
        {
            foreach (var row in rows)
            {
                var trPr = row.TableRowProperties ?? row.PrependChild(new TableRowProperties());
                if (!trPr.Elements<CantSplit>().Any())
                    trPr.PrependChild(new CantSplit());
            }
        }

        if (captionPara is not null &&
            cfg.CaptionPosition.Equals("Above", StringComparison.OrdinalIgnoreCase) &&
            cfg.RequireKeepCaptionWithTable)
        {
            EnsurePPr(captionPara).KeepNext = new KeepNext();
        }
    }

    private static void RecordFix(List<AppliedFixRecord> list, DiagnosticItem diag)
    {
        list.Add(new AppliedFixRecord
        {
            RuleId = diag.RuleId,
            ParagraphIndex = diag.ParagraphIndex,
            PartLocation = diag.PartLocation,
            Message = diag.Message
        });
    }
}
