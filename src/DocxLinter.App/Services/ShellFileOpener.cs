using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows;

namespace DocxLinter.App.Services;

public static class ShellFileOpener
{
    private const uint AssocfNone = 0;
    private const uint AssocstrExecutable = 2;

    [DllImport("Shlwapi.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern int AssocQueryStringW(
        uint flags,
        uint str,
        string pszAssoc,
        string? pszExtra,
        [Out] StringBuilder? pszOut,
        ref uint pcchOut);

    private static bool HasShellOpenAssociation(string extension)
    {
        if (string.IsNullOrEmpty(extension))
            return false;

        try
        {
            uint len = 0;
            _ = AssocQueryStringW(AssocfNone, AssocstrExecutable, extension, "open", null, ref len);
            if (len == 0) return false;

            var sb = new StringBuilder((int)len);
            int hr = AssocQueryStringW(AssocfNone, AssocstrExecutable, extension, "open", sb, ref len);
            if (hr != 0) return false;

            var exePath = sb.ToString().Trim();
            if (string.IsNullOrEmpty(exePath)) return false;
            if (exePath.EndsWith("OpenWith.exe", StringComparison.OrdinalIgnoreCase)) return false;

            return File.Exists(exePath);
        }
        catch
        {
            return false;
        }
    }

    public static void OpenFileWithFallback(string filePath, Window? owner = null)
    {
        if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
            return;

        var ext = Path.GetExtension(filePath).ToLowerInvariant();
        bool isTextLike = ext is ".json" or ".md" or ".txt" or ".log" or ".csv" or ".xml" or ".html";

        if (ext is ".json" or ".md" or ".txt" or ".log" or ".csv" && !HasShellOpenAssociation(ext))
        {
            OpenInNotepad(filePath);
            return;
        }

        try
        {
            Process.Start(new ProcessStartInfo(filePath) { UseShellExecute = true });
        }
        catch (Win32Exception ex)
        {
            if (isTextLike)
            {
                OpenInNotepad(filePath);
                return;
            }

            var choice = MessageBox.Show(
                owner,
                $"関連付けられたアプリケーションが見つからないため、ファイルを開けませんでした。\n\n{ex.Message}\n\n保存先フォルダーを開きますか？",
                "ファイルを開けません - DocxLinter",
                MessageBoxButton.YesNo,
                MessageBoxImage.Warning);

            if (choice == MessageBoxResult.Yes)
            {
                SelectInExplorer(filePath);
            }
        }
    }

    public static void OpenInNotepad(string filePath)
    {
        if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
            return;

        Process.Start(new ProcessStartInfo("notepad.exe", $"\"{filePath}\"")
        {
            UseShellExecute = false
        });
    }

    public static void SelectInExplorer(string filePath)
    {
        if (string.IsNullOrWhiteSpace(filePath))
            return;

        if (File.Exists(filePath))
        {
            Process.Start(new ProcessStartInfo("explorer.exe", $"/select,\"{filePath}\"")
            {
                UseShellExecute = true
            });
        }
        else
        {
            var dir = Path.GetDirectoryName(filePath);
            if (!string.IsNullOrEmpty(dir) && Directory.Exists(dir))
            {
                Process.Start(new ProcessStartInfo(dir) { UseShellExecute = true });
            }
        }
    }
}
