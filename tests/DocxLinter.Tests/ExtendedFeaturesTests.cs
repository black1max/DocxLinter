using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxLinter.Core.Engine;
using DocxLinter.Core.Models;
using DocxLinter.Core.Services;
using Xunit;

namespace DocxLinter.Tests;

public sealed class ExtendedFeaturesTests : IDisposable
{
    private readonly string _tempDir = Path.Combine(Path.GetTempPath(), "DocxLinterExtTests_" + Guid.NewGuid().ToString("N"));

    public ExtendedFeaturesTests()
    {
        Directory.CreateDirectory(_tempDir);
    }

    public void Dispose()
    {
        try { Directory.Delete(_tempDir, true); } catch { }
    }

    private static Table CreateSimpleTable(int rows, int cols)
    {
        var tbl = new Table();
        var grid = new TableGrid();
        for (int c = 0; c < cols; c++)
            grid.AppendChild(new GridColumn { Width = "2500" });
        tbl.AppendChild(grid);
        for (int r = 0; r < rows; r++)
        {
            var tr = new TableRow();
            for (int c = 0; c < cols; c++)
            {
                tr.AppendChild(new TableCell(new Paragraph(new Run(new Text($"R{r + 1}C{c + 1}")))));
            }
            tbl.AppendChild(tr);
        }
        return tbl;
    }

    [Fact]
    public void Tables_Tbl01ToTbl05_CaptionLayoutAndCrossRefs_WorkWithZeroXmlErrors()
    {
        var path = Path.Combine(_tempDir, "tables.docx");
        using (var doc = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.Document = new Document(new Body());
            SampleDocumentGenerator.AddDefaultStyles(main);
            var body = main.Document.Body!;

            body.AppendChild(SampleDocumentGenerator.CreateStyledParagraph("Heading1", "1. 概要"));
            // Table 1 without caption
            body.AppendChild(CreateSimpleTable(3, 2));

            body.AppendChild(SampleDocumentGenerator.CreateStyledParagraph("Heading1", "2. 一覧"));
            // Table 2 with manual caption above
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("表1 パラメータ一覧"));
            body.AppendChild(CreateSimpleTable(2, 2));
            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("詳細は表1および表99を参照してください。"));

            main.Document.Save();
        }

        var profile = LinterProfile.CreateDefault();
        var orch = new AnalysisOrchestrator();
        var res = orch.AnalyzeFile(path, profile);

        Assert.Equal(2, res.TotalTables);
        Assert.Contains(res.Diagnostics, d => d.RuleId == "TBL-01");
        Assert.Contains(res.Diagnostics, d => d.RuleId == "TBL-02");
        Assert.Contains(res.Diagnostics, d => d.RuleId == "TBL-03");
        Assert.Contains(res.Diagnostics, d => d.RuleId == "TBL-04");
        Assert.Contains(res.Diagnostics, d => d.RuleId == "TBL-05");

        // Clean mode
        var cleanOut = Path.Combine(_tempDir, "tables_clean.docx");
        var cleanRes = orch.ApplyAndWrite(path, res, profile, new OutputOptions { Mode = OutputMode.Clean, OutputPath = cleanOut });
        Assert.True(cleanRes.ValidationErrorCount == 0, string.Join("\n", cleanRes.ValidationErrors));

        using (var outDoc = WordprocessingDocument.Open(cleanOut, false))
        {
            var body = outDoc.MainDocumentPart!.Document!.Body!;
            var tables = body.Elements<Table>().ToList();
            Assert.Equal(2, tables.Count);
            Assert.NotNull(tables[0].Elements<TableRow>().First().TableRowProperties?.GetFirstChild<TableHeader>());
            Assert.NotNull(tables[0].Elements<TableRow>().First().TableRowProperties?.GetFirstChild<CantSplit>());
            Assert.Equal(TableRowAlignmentValues.Center, tables[0].GetFirstChild<TableProperties>()?.TableJustification?.Val?.Value);

            var allFields = body.Descendants<Paragraph>().SelectMany(FieldBuilder.ParseFields).ToList();
            Assert.Contains(allFields, f => f.FieldType == ParsedFieldType.Seq && (f.TargetIdentifier?.Contains("表") ?? false));
            Assert.Contains(allFields, f => f.FieldType == ParsedFieldType.Ref);
        }

        // TrackChanges mode
        var trackOut = Path.Combine(_tempDir, "tables_tracked.docx");
        var trackRes = orch.ApplyAndWrite(path, res, profile, new OutputOptions { Mode = OutputMode.TrackChanges, OutputPath = trackOut });
        Assert.Equal(0, trackRes.ValidationErrorCount);
    }

    [Fact]
    public void JapaneseTextNormalization_Txt01ToTxt03_PreservesDecimalsAndFixesText()
    {
        var path = Path.Combine(_tempDir, "text_norm.docx");
        using (var doc = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.Document = new Document(new Body());
            SampleDocumentGenerator.AddDefaultStyles(main);
            var body = main.Document.Body!;

            body.AppendChild(SampleDocumentGenerator.CreatePlainParagraph("バージョン3．14のｶﾞｲﾄﾞﾊﾟﾈﾙです，テストＡＢＣ１２３．   "));
            main.Document.Save();
        }

        var profile = LinterProfile.CreateDefault();
        var orch = new AnalysisOrchestrator();
        var res = orch.AnalyzeFile(path, profile);

        Assert.Contains(res.Diagnostics, d => d.RuleId == "TXT-01");
        Assert.Contains(res.Diagnostics, d => d.RuleId == "TXT-02");
        Assert.Contains(res.Diagnostics, d => d.RuleId == "TXT-03");

        var cleanOut = Path.Combine(_tempDir, "text_norm_clean.docx");
        var writeRes = orch.ApplyAndWrite(path, res, profile, new OutputOptions { Mode = OutputMode.Clean, OutputPath = cleanOut });
        Assert.Equal(0, writeRes.ValidationErrorCount);

        using (var outDoc = WordprocessingDocument.Open(cleanOut, false))
        {
            var p = outDoc.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().First();
            var text = OpenXmlHelpers.GetParagraphPlainText(p);
            // Decimal "3.14" must NOT become "3。14"!
            Assert.Equal("バージョン3.14のガイドパネルです、テストABC123。", text);
        }

        var trackOut = Path.Combine(_tempDir, "text_norm_tracked.docx");
        var trackRes = orch.ApplyAndWrite(path, res, profile, new OutputOptions { Mode = OutputMode.TrackChanges, OutputPath = trackOut });
        Assert.Equal(0, trackRes.ValidationErrorCount);
    }

    [Fact]
    public void SecurityScrubber_Sec01ToSec04_DetectsAndCleansMetadataCommentsRevisionsHiddenText()
    {
        var path = Path.Combine(_tempDir, "security.docx");
        using (var doc = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document))
        {
            doc.PackageProperties.Creator = "SampleAuthor";
            doc.PackageProperties.LastModifiedBy = "SampleEditor";
            var extPart = doc.AddExtendedFilePropertiesPart();
            extPart.Properties = new DocumentFormat.OpenXml.ExtendedProperties.Properties(
                new DocumentFormat.OpenXml.ExtendedProperties.Company("SampleCorp"));

            var main = doc.AddMainDocumentPart();
            main.Document = new Document(new Body());
            SampleDocumentGenerator.AddDefaultStyles(main);
            var body = main.Document.Body!;

            // Paragraph with comment, revision, and hidden text
            var commentsPart = main.AddNewPart<WordprocessingCommentsPart>();
            commentsPart.Comments = new Comments(
                new Comment(new Paragraph(new Run(new Text("社内レビューコメント"))))
                {
                    Id = "1",
                    Author = "Reviewer",
                    Date = DateTime.UtcNow
                });

            body.AppendChild(new Paragraph(
                new CommentRangeStart { Id = "1" },
                new Run(new Text("公開本文")),
                new InsertedRun(new Run(new Text("追記"))) { Id = "1", Author = "Editor", Date = DateTime.UtcNow },
                new DeletedRun(new Run(new DeletedText("削除"))) { Id = "2", Author = "Editor", Date = DateTime.UtcNow },
                new Run(new RunProperties(new Vanish()), new Text("秘密メモ")),
                new CommentRangeEnd { Id = "1" },
                new Run(new CommentReference { Id = "1" })));

            main.Document.Save();
        }

        var profile = LinterProfile.CreateDefault();
        profile.Rules.Security.AutoFixMetadata = true;
        profile.Rules.Security.AutoFixComments = true;
        profile.Rules.Security.AutoFixTrackedChanges = true;
        profile.Rules.Security.AutoFixHiddenText = true;

        var orch = new AnalysisOrchestrator();
        var res = orch.AnalyzeFile(path, profile);

        Assert.Contains(res.Diagnostics, d => d.RuleId == "SEC-01");
        Assert.Contains(res.Diagnostics, d => d.RuleId == "SEC-02");
        Assert.Contains(res.Diagnostics, d => d.RuleId == "SEC-03");
        Assert.Contains(res.Diagnostics, d => d.RuleId == "SEC-04");

        var cleanOut = Path.Combine(_tempDir, "security_clean.docx");
        var writeRes = orch.ApplyAndWrite(path, res, profile, new OutputOptions { Mode = OutputMode.Clean, OutputPath = cleanOut });
        Assert.Equal(0, writeRes.ValidationErrorCount);

        using var outDoc = WordprocessingDocument.Open(cleanOut, false);
        Assert.True(string.IsNullOrEmpty(outDoc.PackageProperties.Creator));
        Assert.True(string.IsNullOrEmpty(outDoc.PackageProperties.LastModifiedBy));
        Assert.True(string.IsNullOrEmpty(outDoc.ExtendedFilePropertiesPart?.Properties?.Company?.Text));
        Assert.Null(outDoc.MainDocumentPart!.WordprocessingCommentsPart);
        var outBody = outDoc.MainDocumentPart.Document!.Body!;
        Assert.Empty(outBody.Descendants<InsertedRun>());
        Assert.Empty(outBody.Descendants<DeletedRun>());
        Assert.Equal("公開本文追記", OpenXmlHelpers.GetParagraphPlainText(outBody.Elements<Paragraph>().First()));
    }
}
