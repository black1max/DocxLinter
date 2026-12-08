using System.IO;
using System.Runtime.InteropServices;

namespace DocxLinter.App.Interop;

public sealed class WordComInteropService
{
    private const int WdActiveEndPageNumber = 3;

    public bool IsWordInstalled => Type.GetTypeFromProgID("Word.Application") is not null;

    public void OpenAndJumpToParagraph(string filePath, int paragraphIndex)
    {
        if (!IsWordInstalled)
            throw new InvalidOperationException("このPCには Microsoft Word がインストールされていないため、COM連携を利用できません。");

        if (!File.Exists(filePath))
            throw new FileNotFoundException("対象ファイルが見つかりません。", filePath);

        var wordType = Type.GetTypeFromProgID("Word.Application")!;
        dynamic wordApp = Activator.CreateInstance(wordType)!;
        try
        {
            wordApp.Visible = true;
            dynamic docs = wordApp.Documents;
            dynamic doc = docs.Open(Path.GetFullPath(filePath), ReadOnly: true);

            int count = (int)doc.Paragraphs.Count;
            if (paragraphIndex >= 1 && paragraphIndex <= count)
            {
                dynamic targetPara = doc.Paragraphs[paragraphIndex];
                targetPara.Range.Select();
            }

            wordApp.Activate();
        }
        catch
        {
            throw;
        }
    }

    public Dictionary<int, int> GetParagraphPageNumbers(string filePath, bool updateFields = false)
    {
        var map = new Dictionary<int, int>();
        if (!IsWordInstalled || !File.Exists(filePath)) return map;

        var wordType = Type.GetTypeFromProgID("Word.Application")!;
        dynamic? wordApp = null;
        dynamic? doc = null;
        try
        {
            wordApp = Activator.CreateInstance(wordType)!;
            wordApp.Visible = false;
            wordApp.DisplayAlerts = 0; // wdAlertsNone

            dynamic docs = wordApp.Documents;
            doc = docs.Open(Path.GetFullPath(filePath), ReadOnly: true);

            if (updateFields)
            {
                doc.Fields.Update();
            }

            int count = (int)doc.Paragraphs.Count;
            for (int i = 1; i <= count; i++)
            {
                dynamic para = doc.Paragraphs[i];
                int page = (int)para.Range.Information[WdActiveEndPageNumber];
                map[i] = page;
            }
        }
        finally
        {
            if (doc is not null)
            {
                try { doc.Close(SaveChanges: false); } catch { }
                Marshal.FinalReleaseComObject(doc);
            }
            if (wordApp is not null)
            {
                try { wordApp.Quit(SaveChanges: false); } catch { }
                Marshal.FinalReleaseComObject(wordApp);
            }
        }

        return map;
    }
}
