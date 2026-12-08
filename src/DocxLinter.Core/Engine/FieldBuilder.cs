using System.Text;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;

namespace DocxLinter.Core.Engine;

public enum ParsedFieldType
{
    Other,
    Seq,
    StyleRef,
    Ref,
    Toc
}

public sealed class ParsedField
{
    public ParsedFieldType FieldType { get; init; }
    public string Instruction { get; init; } = "";
    public string? TargetIdentifier { get; init; }
    public string CachedResult { get; init; } = "";
    public List<OpenXmlElement> Elements { get; init; } = [];
    public bool IsSimpleField { get; init; }
}

public static class FieldBuilder
{
    private static readonly Regex SeqRegex = new(@"^\s*SEQ\s+([^\s\\]+)", RegexOptions.IgnoreCase | RegexOptions.Compiled);
    private static readonly Regex StyleRefRegex = new(@"^\s*STYLEREF\s+([^\s\\]+)", RegexOptions.IgnoreCase | RegexOptions.Compiled);
    private static readonly Regex RefRegex = new(@"^\s*REF\s+([^\s\\]+)", RegexOptions.IgnoreCase | RegexOptions.Compiled);

    public static List<ParsedField> ParseFields(Paragraph p)
    {
        var results = new List<ParsedField>();

        foreach (var sf in p.Elements<SimpleField>())
        {
            var instr = sf.Instruction?.Value ?? "";
            var cached = string.Concat(sf.Descendants<Text>().Select(t => t.Text));
            var (ft, target) = ClassifyInstruction(instr);
            results.Add(new ParsedField
            {
                FieldType = ft,
                Instruction = instr,
                TargetIdentifier = target,
                CachedResult = cached,
                Elements = [sf],
                IsSimpleField = true
            });
        }

        // Complex fields
        bool inField = false;
        bool inResult = false;
        int depth = 0;
        var instrSb = new StringBuilder();
        var cachedSb = new StringBuilder();
        var currentElements = new List<OpenXmlElement>();

        foreach (var child in p.ChildElements)
        {
            if (child is Run run)
            {
                var fc = run.GetFirstChild<FieldChar>();
                if (fc?.FieldCharType?.Value == FieldCharValues.Begin)
                {
                    if (!inField)
                    {
                        inField = true;
                        inResult = false;
                        depth = 1;
                        instrSb.Clear();
                        cachedSb.Clear();
                        currentElements = [run];
                    }
                    else
                    {
                        depth++;
                        currentElements.Add(run);
                    }
                    continue;
                }

                if (inField)
                {
                    currentElements.Add(run);
                    if (fc?.FieldCharType?.Value == FieldCharValues.Separate && depth == 1)
                    {
                        inResult = true;
                        continue;
                    }
                    if (fc?.FieldCharType?.Value == FieldCharValues.End)
                    {
                        depth--;
                        if (depth <= 0)
                        {
                            var instr = instrSb.ToString();
                            var (ft, target) = ClassifyInstruction(instr);
                            results.Add(new ParsedField
                            {
                                FieldType = ft,
                                Instruction = instr,
                                TargetIdentifier = target,
                                CachedResult = cachedSb.ToString(),
                                Elements = currentElements,
                                IsSimpleField = false
                            });
                            inField = false;
                            inResult = false;
                            depth = 0;
                        }
                        continue;
                    }

                    if (!inResult)
                    {
                        foreach (var code in run.Elements<FieldCode>())
                        {
                            instrSb.Append(code.Text);
                        }
                    }
                    else
                    {
                        foreach (var t in run.Elements<Text>())
                        {
                            cachedSb.Append(t.Text);
                        }
                    }
                }
            }
            else if (inField)
            {
                currentElements.Add(child);
            }
        }

        return results;
    }

    public static (ParsedFieldType Type, string? Target) ClassifyInstruction(string instruction)
    {
        var trimmed = instruction.Trim();
        if (trimmed.StartsWith("TOC", StringComparison.OrdinalIgnoreCase))
            return (ParsedFieldType.Toc, null);

        var seqM = SeqRegex.Match(trimmed);
        if (seqM.Success)
            return (ParsedFieldType.Seq, seqM.Groups[1].Value.Trim('"'));

        var styleRefM = StyleRefRegex.Match(trimmed);
        if (styleRefM.Success)
            return (ParsedFieldType.StyleRef, styleRefM.Groups[1].Value.Trim('"'));

        var refM = RefRegex.Match(trimmed);
        if (refM.Success)
            return (ParsedFieldType.Ref, refM.Groups[1].Value.Trim('"'));

        return (ParsedFieldType.Other, null);
    }

    public static List<Run> CreateComplexFieldRuns(string instruction, string cachedDisplayText, RunProperties? templateRPr = null)
    {
        Run CloneRun(OpenXmlElement inner)
        {
            var r = new Run();
            if (templateRPr is not null)
                r.RunProperties = (RunProperties)templateRPr.CloneNode(true);
            r.AppendChild(inner);
            return r;
        }

        return
        [
            CloneRun(new FieldChar { FieldCharType = FieldCharValues.Begin }),
            CloneRun(new FieldCode($" {instruction.Trim()} ") { Space = SpaceProcessingModeValues.Preserve }),
            CloneRun(new FieldChar { FieldCharType = FieldCharValues.Separate }),
            CloneRun(new Text(cachedDisplayText) { Space = SpaceProcessingModeValues.Preserve }),
            CloneRun(new FieldChar { FieldCharType = FieldCharValues.End })
        ];
    }

    public static void UpdateComplexFieldCachedText(ParsedField field, string newCachedText)
    {
        if (field.IsSimpleField && field.Elements.FirstOrDefault() is SimpleField sf)
        {
            sf.RemoveAllChildren<Run>();
            sf.AppendChild(new Run(new Text(newCachedText) { Space = SpaceProcessingModeValues.Preserve }));
            return;
        }

        bool pastSeparate = false;
        var runsToRemove = new List<Run>();
        Run? separateRun = null;
        RunProperties? sampleRPr = null;

        foreach (var el in field.Elements)
        {
            if (el is not Run run) continue;
            var fc = run.GetFirstChild<FieldChar>();
            if (fc?.FieldCharType?.Value == FieldCharValues.Separate)
            {
                pastSeparate = true;
                separateRun = run;
                continue;
            }
            if (fc?.FieldCharType?.Value == FieldCharValues.End)
            {
                break;
            }
            if (pastSeparate)
            {
                sampleRPr ??= run.RunProperties is not null ? (RunProperties)run.RunProperties.CloneNode(true) : null;
                runsToRemove.Add(run);
            }
        }

        if (separateRun is not null)
        {
            var newRun = new Run();
            if (sampleRPr is not null) newRun.RunProperties = sampleRPr;
            newRun.AppendChild(new Text(newCachedText) { Space = SpaceProcessingModeValues.Preserve });
            separateRun.InsertAfterSelf(newRun);

            foreach (var old in runsToRemove)
            {
                old.Remove();
            }
        }
    }
}
