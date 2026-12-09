using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxLinter.Core.Engine;
using DocxLinter.Core.Models;
using DocxLinter.Core.Services;
using Xunit;

namespace DocxLinter.Tests;

public sealed class ProseProofreadingTests : IDisposable
{
    private readonly string _tempDir = Path.Combine(Path.GetTempPath(), "DocxLinterProseTests_" + Guid.NewGuid().ToString("N"));

    public ProseProofreadingTests()
    {
        Directory.CreateDirectory(_tempDir);
    }

    public void Dispose()
    {
        try { Directory.Delete(_tempDir, true); } catch { }
    }

    private string CreateDocx(string name, Action<Body> populate)
    {
        var path = Path.Combine(_tempDir, name);
        using (var doc = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.Document = new Document(new Body());
            SampleDocumentGenerator.AddDefaultStyles(main);
            populate(main.Document.Body!);
            main.Document.Save();
        }
        return path;
    }

    [Fact]
    public void Prs01_WritingStyleMix_AutoDetectsMajorityAndConvertsCleanly()
    {
        var path = CreateDocx("prs01.docx", body =>
        {
            body.AppendChild(SampleDocumentGenerator.CreateStyledParagraph("Heading1", "1. 文体検証"));
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("本システムは設定を読み込みます。"));
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("出力結果は別ファイルへ保存します。"));
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("「設定は不要である。」という引用文は対象外です。"));
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("ただし異常時は中断する。仕様は変更ではない。これは常体である。"));
        });

        var profile = LinterProfile.CreateDefault();
        profile.Rules.Prose.AutoFixWritingStyleMix = true;
        profile.Rules.Prose.PreferredWritingStyle = "Auto";

        var orch = new AnalysisOrchestrator();
        var res = orch.AnalyzeFile(path, profile);

        var prs01 = res.Diagnostics.Where(d => d.RuleId == "PRS-01").ToList();
        Assert.Single(prs01);
        Assert.Equal(5, prs01[0].ParagraphIndex);
        Assert.True(prs01[0].CanAutoFix);

        var cleanOut = Path.Combine(_tempDir, "prs01_clean.docx");
        var writeRes = orch.ApplyAndWrite(path, res, profile, new OutputOptions { Mode = OutputMode.Clean, OutputPath = cleanOut });
        Assert.Equal(0, writeRes.ValidationErrorCount);

        using var outDoc = WordprocessingDocument.Open(cleanOut, false);
        var paras = outDoc.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().ToList();
        Assert.Equal("「設定は不要である。」という引用文は対象外です。", OpenXmlHelpers.GetParagraphPlainText(paras[3]));
        Assert.Equal("ただし異常時は中断します。仕様は変更ではありません。これは常体です。", OpenXmlHelpers.GetParagraphPlainText(paras[4]));
    }

    [Fact]
    public void Prs02_OrthographyKatakanaAndCustomDictionary_UnifiesSafelyWithoutCorruptingCompounds()
    {
        var path = CreateDocx("prs02.docx", body =>
        {
            // Split runs to verify cross-run coalescing & normal replacements
            body.AppendChild(new Paragraph(
                new ParagraphProperties(new ParagraphStyleId { Val = "Normal" }),
                new Run(new Text("サーバの")),
                new Run(new Text("設定をご確認致します。結果が一致します。")),
                new Run(new Text("実行する事が出来ます。出来事は対象外です。"))));
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("サーバーとサーバントの比較です。インターフェースを統一します。"));
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("別の箇所ではインタフェースと旧製品名を使います。"));
        });

        var profile = LinterProfile.CreateDefault();
        profile.Rules.Prose.CustomTerms.Add(new TermReplacementEntry
        {
            Source = "旧製品名",
            Target = "DocxLinter",
            Note = "製品名統一"
        });

        var orch = new AnalysisOrchestrator();
        var res = orch.AnalyzeFile(path, profile);
        Assert.Equal(2, res.Diagnostics.Count(d => d.RuleId == "PRS-02"));

        var cleanOut = Path.Combine(_tempDir, "prs02_clean.docx");
        var writeRes = orch.ApplyAndWrite(path, res, profile, new OutputOptions { Mode = OutputMode.Clean, OutputPath = cleanOut });
        Assert.Equal(0, writeRes.ValidationErrorCount);

        using (var outDoc = WordprocessingDocument.Open(cleanOut, false))
        {
            var paras = outDoc.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().ToList();
            var p1 = OpenXmlHelpers.GetParagraphPlainText(paras[0]);
            var p2 = OpenXmlHelpers.GetParagraphPlainText(paras[1]);
            var p3 = OpenXmlHelpers.GetParagraphPlainText(paras[2]);

            Assert.Contains("サーバーの設定をご確認いたします。", p1);
            Assert.Contains("結果が一致します。", p1);
            Assert.Contains("実行することができます。", p1);
            Assert.Contains("出来事は対象外です。", p1);

            Assert.Contains("サーバーとサーバントの比較です。", p2);
            Assert.Contains("インターフェースとDocxLinterを使います。", p3);
        }

        // TrackChanges mode must also succeed cleanly
        var trackOut = Path.Combine(_tempDir, "prs02_tracked.docx");
        var trackRes = orch.ApplyAndWrite(path, res, profile, new OutputOptions { Mode = OutputMode.TrackChanges, OutputPath = trackOut });
        Assert.Equal(0, trackRes.ValidationErrorCount);
    }

    [Fact]
    public void Prs03_BracketPairing_DetectsUnclosedStrayAndCrossedBrackets()
    {
        var path = CreateDocx("prs03.docx", body =>
        {
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("正常な「括弧（ネスト）の例」です。"));
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("1) 箇条書き風マーカーは許容します。"));
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("ここには「閉じ忘れの括弧があります。"));
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("ここは「（入れ子がねじれ」）ています。"));
        });

        var profile = LinterProfile.CreateDefault();
        var orch = new AnalysisOrchestrator();
        var res = orch.AnalyzeFile(path, profile);

        var prs03 = res.Diagnostics.Where(d => d.RuleId == "PRS-03").ToList();
        Assert.Equal(2, prs03.Count);
        Assert.Contains(prs03, d => d.ParagraphIndex == 3);
        Assert.Contains(prs03, d => d.ParagraphIndex == 4);
        Assert.All(prs03, d => Assert.False(d.CanAutoFix));
    }

    [Fact]
    public void Prs04_GrammarRaNukiTautologyAndRedundancy_DetectsAndFixes()
    {
        var path = CreateDocx("prs04.docx", body =>
        {
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("まず最初に画面が見れることを確認する。"));
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("違和感を感じる場合は再実行することが可能である。"));
        });

        var profile = LinterProfile.CreateDefault();
        profile.Rules.Prose.AutoFixGrammarAndRedundancy = true;

        var orch = new AnalysisOrchestrator();
        var res = orch.AnalyzeFile(path, profile);
        Assert.Equal(2, res.Diagnostics.Count(d => d.RuleId == "PRS-04"));

        var cleanOut = Path.Combine(_tempDir, "prs04_clean.docx");
        var writeRes = orch.ApplyAndWrite(path, res, profile, new OutputOptions { Mode = OutputMode.Clean, OutputPath = cleanOut });
        Assert.Equal(0, writeRes.ValidationErrorCount);

        using var outDoc = WordprocessingDocument.Open(cleanOut, false);
        var paras = outDoc.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().ToList();
        Assert.Equal("まず画面が見られることを確認する。", OpenXmlHelpers.GetParagraphPlainText(paras[0]));
        Assert.Equal("違和感を覚える場合は再実行できる。", OpenXmlHelpers.GetParagraphPlainText(paras[1]));
    }

    [Fact]
    public void Prs05_Readability_DetectsLongSentenceExcessCommasNoChainAndKanjiCluster()
    {
        var path = CreateDocx("prs05.docx", body =>
        {
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph(
                "本機能は、設定を読み込み、内容を検証し、結果を集計し、履歴を保存し、通知を送信する処理です。"));
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph(
                "システムの設定の項目の内容の検証結果を確認します。"));
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph(
                "大規模分散データベース管理システム構築運用保守計画書を確認します。"));
        });

        var profile = LinterProfile.CreateDefault();
        profile.Rules.Prose.MaxSentenceLength = 40;
        profile.Rules.Prose.MaxCommasPerSentence = 3;
        profile.Rules.Prose.MaxConsecutiveNoParticles = 3;
        profile.Rules.Prose.MaxConsecutiveKanji = 8;

        var orch = new AnalysisOrchestrator();
        var res = orch.AnalyzeFile(path, profile);

        var prs05 = res.Diagnostics.Where(d => d.RuleId == "PRS-05").ToList();
        Assert.Equal(3, prs05.Count);
        Assert.Contains("1文の長さ", prs05[0].Comparisons.Select(c => c.PropertyName));
        Assert.Contains("1文内の読点数", prs05[0].Comparisons.Select(c => c.PropertyName));
        Assert.Contains("助詞「の」の連続", prs05[1].Comparisons.Select(c => c.PropertyName));
        Assert.Contains("漢字の連続文字数", prs05[2].Comparisons.Select(c => c.PropertyName));
    }

    [Fact]
    public void Prs06_PlatformDependentChars_ExpandsInCleanAndStackedTrackChangesModes()
    {
        var path = CreateDocx("prs06.docx", body =>
        {
            // Stacked TXT-01 (comma) + PRS-02 (出来る) + PRS-06 (①㈱㋿㎝Ⅱ) on the same paragraph
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph(
                "㋿7年に㈱サンプルが幅10㎝の部品①（Ⅱ型）を確認する事が出来る，"));
        });

        var profile = LinterProfile.CreateDefault();
        var orch = new AnalysisOrchestrator();
        var res = orch.AnalyzeFile(path, profile);

        Assert.Contains(res.Diagnostics, d => d.RuleId == "TXT-01");
        Assert.Contains(res.Diagnostics, d => d.RuleId == "PRS-02");
        Assert.Contains(res.Diagnostics, d => d.RuleId == "PRS-06");

        var cleanOut = Path.Combine(_tempDir, "prs06_clean.docx");
        var cleanRes = orch.ApplyAndWrite(path, res, profile, new OutputOptions { Mode = OutputMode.Clean, OutputPath = cleanOut });
        Assert.Equal(0, cleanRes.ValidationErrorCount);

        using (var outDoc = WordprocessingDocument.Open(cleanOut, false))
        {
            var text = OpenXmlHelpers.GetParagraphPlainText(outDoc.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().First());
            Assert.Equal("令和7年に株式会社サンプルが幅10cmの部品(1)（II型）を確認することができる、", text);
        }

        var trackOut = Path.Combine(_tempDir, "prs06_tracked.docx");
        var trackRes = orch.ApplyAndWrite(path, res, profile, new OutputOptions { Mode = OutputMode.TrackChanges, OutputPath = trackOut });
        Assert.True(trackRes.ValidationErrorCount == 0, string.Join("\n", trackRes.ValidationErrors));

        var commentOut = Path.Combine(_tempDir, "prs06_commented.docx");
        var commentRes = orch.ApplyAndWrite(path, res, profile, new OutputOptions { Mode = OutputMode.CommentsOnly, OutputPath = commentOut });
        Assert.Equal(0, commentRes.ValidationErrorCount);
    }
}
