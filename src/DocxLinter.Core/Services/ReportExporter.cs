using System.Net;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using DocxLinter.Core.Models;

namespace DocxLinter.Core.Services;

public static class ReportExporter
{
    private static readonly JsonSerializerOptions JsonOptions = new()
    {
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        WriteIndented = true,
        Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping,
        Converters = { new JsonStringEnumConverter(JsonNamingPolicy.CamelCase) }
    };

    public static void Export(AnalysisResult result, string outputPath, ReportFormat format)
    {
        var dir = Path.GetDirectoryName(outputPath);
        if (!string.IsNullOrWhiteSpace(dir))
            Directory.CreateDirectory(dir);

        switch (format)
        {
            case ReportFormat.Csv:
                File.WriteAllText(outputPath, BuildCsv(result), new UTF8Encoding(encoderShouldEmitUTF8Identifier: true));
                break;
            case ReportFormat.Html:
                File.WriteAllText(outputPath, BuildHtml(result), new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
                break;
            case ReportFormat.Json:
                File.WriteAllText(outputPath, BuildJson(result), new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
                break;
        }
    }

    public static string BuildCsv(AnalysisResult result)
    {
        var sb = new StringBuilder();
        sb.AppendLine("ファイル名,箇所,パート,ルールID,ルール名,重大度,内容,現在値,期待値,自動修正可能,抜粋テキスト");

        var fileName = Path.GetFileName(result.FilePath);
        foreach (var d in result.Diagnostics)
        {
            var currentVal = string.Join(" / ", d.Comparisons.Select(c => $"{c.PropertyName}: {c.CurrentEffectiveValue}"));
            var expectedVal = string.Join(" / ", d.Comparisons.Select(c => $"{c.PropertyName}: {c.ExpectedOrFixedValue}"));
            sb.AppendLine(string.Join(",",
                CsvEscape(fileName),
                CsvEscape(d.LocationLabel),
                CsvEscape(d.PartLocation),
                CsvEscape(d.RuleId),
                CsvEscape(d.RuleName),
                CsvEscape(d.Severity.ToString()),
                CsvEscape(d.Message),
                CsvEscape(currentVal),
                CsvEscape(expectedVal),
                CsvEscape(d.CanAutoFix ? "はい" : "いいえ"),
                CsvEscape(d.ExcerptText)));
        }

        return sb.ToString();
    }

    public static string BuildJson(AnalysisResult result)
    {
        var safeResult = new
        {
            fileName = Path.GetFileName(result.FilePath),
            result.ProfileName,
            result.TotalParagraphs,
            result.TotalFigures,
            result.TotalViolations,
            result.AutoFixableCount,
            result.ElapsedMilliseconds,
            diagnostics = result.Diagnostics.Select(d => new
            {
                d.LocationLabel,
                d.ParagraphIndex,
                d.PageNumber,
                d.PartLocation,
                d.RuleId,
                d.RuleName,
                d.Severity,
                d.Message,
                d.ExcerptText,
                d.CanAutoFix,
                d.Comparisons
            }),
            result.FigureMappings
        };

        return JsonSerializer.Serialize(safeResult, JsonOptions);
    }

    public static string BuildHtml(AnalysisResult result)
    {
        var sb = new StringBuilder();
        var fileName = WebUtility.HtmlEncode(Path.GetFileName(result.FilePath));
        sb.AppendLine("<!DOCTYPE html><html lang=\"ja\"><head><meta charset=\"utf-8\">");
        sb.AppendLine($"<title>診断レポート - {fileName}</title>");
        sb.AppendLine("<style>");
        sb.AppendLine("body{font-family:'Yu Gothic UI','Meiryo',sans-serif;margin:24px;color:#1f2937;background:#f8fafc;}");
        sb.AppendLine("h1{font-size:20px;margin-bottom:8px;} .summary{background:#fff;border:1px solid #e2e8f0;padding:12px 16px;border-radius:8px;margin-bottom:16px;}");
        sb.AppendLine("table{width:100%;border-collapse:collapse;background:#fff;font-size:13px;} th,td{border:1px solid #e2e8f0;padding:8px 10px;text-align:left;vertical-align:top;}");
        sb.AppendLine("th{background:#f1f5f9;font-weight:600;} .badge{padding:2px 8px;border-radius:10px;font-size:11px;font-weight:600;display:inline-block;}");
        sb.AppendLine(".Error{background:#fee2e2;color:#991b1b;} .Warning{background:#fef3c7;color:#92400e;} .Info{background:#dbeafe;color:#1e40af;}");
        sb.AppendLine("</style></head><body>");
        sb.AppendLine($"<h1>MS Word 書式診断レポート: {fileName}</h1>");
        sb.AppendLine($"<div class=\"summary\">ルール: <strong>{WebUtility.HtmlEncode(result.ProfileName)}</strong> | 全 {result.TotalParagraphs} 段落 / 図 {result.TotalFigures} 点 / 違反 <strong>{result.TotalViolations}</strong> 件 (自動修正可能 {result.AutoFixableCount} 件) | 解析時間 {result.ElapsedMilliseconds} ms</div>");
        sb.AppendLine("<table><thead><tr><th>箇所</th><th>ルール</th><th>重大度</th><th>内容</th><th>現在値 → 修正後</th><th>抜粋</th></tr></thead><tbody>");

        foreach (var d in result.Diagnostics)
        {
            var comp = string.Join("<br>", d.Comparisons.Select(c =>
                $"{WebUtility.HtmlEncode(c.PropertyName)}: {WebUtility.HtmlEncode(c.CurrentEffectiveValue)} → {WebUtility.HtmlEncode(c.ExpectedOrFixedValue)}"));
            sb.AppendLine($"<tr><td>{WebUtility.HtmlEncode(d.LocationLabel)}</td><td>{WebUtility.HtmlEncode(d.RuleId)}</td><td><span class=\"badge {d.Severity}\">{d.Severity}</span></td><td>{WebUtility.HtmlEncode(d.Message)}</td><td>{comp}</td><td>{WebUtility.HtmlEncode(d.ExcerptText)}</td></tr>");
        }

        sb.AppendLine("</tbody></table></body></html>");
        return sb.ToString();
    }

    private static string CsvEscape(string? val)
    {
        val ??= "";
        if (val.Contains(',') || val.Contains('"') || val.Contains('\n') || val.Contains('\r'))
        {
            return "\"" + val.Replace("\"", "\"\"") + "\"";
        }
        return val;
    }
}
