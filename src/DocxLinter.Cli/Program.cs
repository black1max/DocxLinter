using DocxLinter.Core.Models;
using DocxLinter.Core.Services;

namespace DocxLinter.Cli;

internal static class Program
{
    public static int Main(string[] args)
    {
        Console.OutputEncoding = System.Text.Encoding.UTF8;

        if (args.Length == 0 || args[0] is "-h" or "--help")
        {
            PrintUsage();
            return 0;
        }

        var command = args[0].ToLowerInvariant();
        try
        {
            return command switch
            {
                "analyze" => RunAnalyze(args[1..]),
                "clean" => RunClean(args[1..]),
                "import-template" => RunImportTemplate(args[1..]),
                "generate-sample" => RunGenerateSample(args[1..]),
                "manual" => RunManual(),
                _ => UnknownCommand(command)
            };
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"エラー: {ex.Message}");
            return 1;
        }
    }

    private static int RunAnalyze(string[] args)
    {
        if (args.Length == 0)
        {
            Console.Error.WriteLine("入力ファイルまたはフォルダーを指定してください。");
            return 1;
        }

        string input = args[0];
        string? rulePath = GetArgValue(args, "--rule");
        string? reportPath = GetArgValue(args, "--report");

        var profile = LoadProfile(rulePath);
        var files = CollectDocxFiles(input);
        var orchestrator = new AnalysisOrchestrator();

        foreach (var file in files)
        {
            var result = orchestrator.AnalyzeFile(file, profile);
            Console.WriteLine($"[{Path.GetFileName(file)}] 全{result.TotalParagraphs}段落 / 図{result.TotalFigures}点 / 違反{result.TotalViolations}件 / 自動修正可能{result.AutoFixableCount}件 ({result.ElapsedMilliseconds} ms)");
            foreach (var d in result.Diagnostics)
            {
                Console.WriteLine($"  - [{d.RuleId}] ({d.Severity}) {d.LocationLabel}: {d.Message}");
            }

            if (!string.IsNullOrWhiteSpace(reportPath))
            {
                var targetReport = files.Count == 1
                    ? reportPath
                    : Path.Combine(
                        Path.GetDirectoryName(reportPath) ?? ".",
                        $"{Path.GetFileNameWithoutExtension(file)}_{Path.GetFileName(reportPath)}");

                var fmt = Path.GetExtension(targetReport).ToLowerInvariant() switch
                {
                    ".html" => ReportFormat.Html,
                    ".json" => ReportFormat.Json,
                    _ => ReportFormat.Csv
                };
                ReportExporter.Export(result, targetReport, fmt);
                Console.WriteLine($"  レポート出力: {targetReport}");
            }
        }

        return 0;
    }

    private static int RunClean(string[] args)
    {
        if (args.Length == 0)
        {
            Console.Error.WriteLine("入力ファイルまたはフォルダーを指定してください。");
            return 1;
        }

        string input = args[0];
        string? rulePath = GetArgValue(args, "--rule");
        string modeArg = GetArgValue(args, "--mode") ?? "clean";
        string? outArg = GetArgValue(args, "--out");

        var mode = modeArg.ToLowerInvariant() switch
        {
            "clean" => OutputMode.Clean,
            "track" or "trackchanges" => OutputMode.TrackChanges,
            "comment" or "comments" => OutputMode.CommentsOnly,
            "report" => OutputMode.ReportOnly,
            _ => throw new ArgumentException($"不明な出力モードです: {modeArg}")
        };

        var profile = LoadProfile(rulePath);
        var files = CollectDocxFiles(input);
        var orchestrator = new AnalysisOrchestrator();

        foreach (var file in files)
        {
            var analysis = orchestrator.AnalyzeFile(file, profile);
            string? resolvedOut = null;
            if (!string.IsNullOrWhiteSpace(outArg))
            {
                resolvedOut = files.Count == 1 && !Directory.Exists(outArg)
                    ? outArg
                    : Path.Combine(outArg, Path.GetFileNameWithoutExtension(file) + $"_{modeArg}.docx");
            }

            var options = new OutputOptions
            {
                Mode = mode,
                OutputPath = resolvedOut,
                WriteAuditLog = true
            };

            var writeRes = orchestrator.ApplyAndWrite(file, analysis, profile, options);
            Console.WriteLine($"[{Path.GetFileName(file)}] -> {writeRes.OutputPath} (適用 {writeRes.AppliedCount} 件, XML検証エラー {writeRes.ValidationErrorCount} 件)");
            if (writeRes.ValidationErrorCount > 0)
            {
                foreach (var err in writeRes.ValidationErrors.Take(5))
                    Console.Error.WriteLine($"  XMLエラー: {err}");
            }
        }

        return 0;
    }

    private static int RunImportTemplate(string[] args)
    {
        if (args.Length == 0)
        {
            Console.Error.WriteLine("テンプレート (.dotx / .docx) を指定してください。");
            return 1;
        }

        string tpl = args[0];
        string outPath = GetArgValue(args, "--out") ?? "imported-rule.json";
        var profile = TemplateRuleImporter.ImportFromTemplate(tpl);
        profile.SaveToFile(outPath);
        Console.WriteLine($"テンプレートからルールJSONを出力しました: {outPath}");
        return 0;
    }

    private static int RunGenerateSample(string[] args)
    {
        string outPath = args.Length > 0 ? args[0] : "sample_broken.docx";
        SampleDocumentGenerator.GenerateSampleDocument(outPath);
        Console.WriteLine($"サンプル文書を生成しました: {outPath}");
        return 0;
    }

    private static int RunManual()
    {
        string manualPath = Path.Combine(AppContext.BaseDirectory, "docs", "USER_MANUAL.md");
        if (!File.Exists(manualPath))
        {
            Console.Error.WriteLine("取扱説明書 (docs\\USER_MANUAL.md) が見つかりません。");
            return 1;
        }
        Console.WriteLine(File.ReadAllText(manualPath));
        return 0;
    }

    private static LinterProfile LoadProfile(string? rulePath)
    {
        if (!string.IsNullOrWhiteSpace(rulePath))
            return LinterProfile.LoadFromFile(rulePath);

        var defaultPreset = Path.Combine(AppContext.BaseDirectory, "presets", "japanese-tech-spec.json");
        if (File.Exists(defaultPreset))
            return LinterProfile.LoadFromFile(defaultPreset);

        return LinterProfile.CreateDefault();
    }

    private static List<string> CollectDocxFiles(string input)
    {
        if (File.Exists(input))
            return [Path.GetFullPath(input)];

        if (Directory.Exists(input))
        {
            var files = Directory.GetFiles(input, "*.docx", SearchOption.TopDirectoryOnly)
                .Where(f => !Path.GetFileName(f).StartsWith("~$", StringComparison.Ordinal))
                .ToList();
            if (files.Count == 0)
                throw new FileNotFoundException("フォルダー内に .docx ファイルが見つかりませんでした。", input);
            return files;
        }

        throw new FileNotFoundException("入力パスが見つかりません。", input);
    }

    private static string? GetArgValue(string[] args, string flag)
    {
        for (int i = 0; i < args.Length - 1; i++)
        {
            if (string.Equals(args[i], flag, StringComparison.OrdinalIgnoreCase))
                return args[i + 1];
        }
        return null;
    }

    private static int UnknownCommand(string cmd)
    {
        Console.Error.WriteLine($"不明なコマンド: {cmd}");
        PrintUsage();
        return 1;
    }

    private static void PrintUsage()
    {
        Console.WriteLine("""
            DocxLinter CLI
            使用方法:
              DocxLinter.Cli analyze <input.docx|dir> [--rule <preset.json>] [--report <out.csv|html|json>]
              DocxLinter.Cli clean <input.docx|dir> [--rule <preset.json>] [--mode clean|track|comment|report] [--out <path>]
              DocxLinter.Cli import-template <template.dotx|docx> --out <rule.json>
              DocxLinter.Cli generate-sample <output.docx>
              DocxLinter.Cli manual
            """);
    }
}
