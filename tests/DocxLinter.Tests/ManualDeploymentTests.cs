using System.Text.Json;
using Xunit;

namespace DocxLinter.Tests;

public sealed class ManualDeploymentTests
{
    private static string FindRepoRoot()
    {
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        while (dir is not null && !File.Exists(Path.Combine(dir.FullName, "DocxLinter.slnx")))
        {
            dir = dir.Parent;
        }
        return dir?.FullName ?? throw new DirectoryNotFoundException("DocxLinter.slnx が見つかりませんでした。");
    }

    [Fact]
    public void UserManual_ExistsInDocsFolder_AndContainsNoPersonalUsername()
    {
        var root = FindRepoRoot();
        var manualPath = Path.Combine(root, "docs", "USER_MANUAL.md");
        Assert.True(File.Exists(manualPath), $"Manual not found at {manualPath}");

        var content = File.ReadAllText(manualPath);
        Assert.Contains("出力モード", content);
        Assert.Contains("IND-01", content);
        Assert.Contains("FIG-01", content);
        Assert.Contains("トラブルシューティング", content);
        Assert.Contains("リボン", content);
        Assert.Contains("ファイルを閉じる", content);

        if (!string.IsNullOrEmpty(Environment.UserName))
        {
            Assert.DoesNotContain(Environment.UserName, content, StringComparison.OrdinalIgnoreCase);
        }
    }

    [Fact]
    public void SolutionAndVsCodeDebugConfig_AreValid()
    {
        var root = FindRepoRoot();
        Assert.True(File.Exists(Path.Combine(root, "DocxLinter.slnx")));
        Assert.False(File.Exists(Path.Combine(root, "DocxLinter.sln")));

        string[] vscodeFiles =
        [
            Path.Combine(root, ".vscode", "launch.json"),
            Path.Combine(root, ".vscode", "tasks.json"),
            Path.Combine(root, ".vscode", "settings.json"),
            Path.Combine(root, ".vscode", "extensions.json")
        ];

        var jsonOpts = new JsonDocumentOptions
        {
            CommentHandling = JsonCommentHandling.Skip,
            AllowTrailingCommas = true
        };

        foreach (var file in vscodeFiles)
        {
            Assert.True(File.Exists(file), $"Missing VS Code config: {file}");
            using var doc = JsonDocument.Parse(File.ReadAllText(file), jsonOpts);
        }

        using var settingsDoc = JsonDocument.Parse(File.ReadAllText(Path.Combine(root, ".vscode", "settings.json")), jsonOpts);
        Assert.Equal("DocxLinter.slnx", settingsDoc.RootElement.GetProperty("dotnet.defaultSolution").GetString());

        var launchText = File.ReadAllText(Path.Combine(root, ".vscode", "launch.json"));
        Assert.Contains("net10.0-windows", launchText);
        Assert.Contains("net10.0/", launchText);
        Assert.DoesNotContain("net8.0", launchText);
    }

    [Fact]
    public void SingleExeBatchScript_ExistsAndHasExpectedPublishSettings()
    {
        var root = FindRepoRoot();
        var batPath = Path.Combine(root, "mk_single_exe.bat");
        Assert.True(File.Exists(batPath), $"Batch file not found at {batPath}");
        Assert.False(File.Exists(Path.Combine(root, "mk_singel_exe.bat")));

        var content = File.ReadAllText(batPath);
        Assert.Contains("PublishSingleFile=true", content);
        Assert.Contains("IncludeNativeLibrariesForSelfExtract=true", content);

        if (!string.IsNullOrEmpty(Environment.UserName))
        {
            Assert.DoesNotContain(Environment.UserName, content, StringComparison.OrdinalIgnoreCase);
        }
    }

    [Fact]
    public void ApplicationIcon_IsValidMultiResolutionIco_AndConfiguredInProject()
    {
        var root = FindRepoRoot();
        var icoPath = Path.Combine(root, "src", "DocxLinter.App", "Assets", "app.ico");
        var pngPath = Path.Combine(root, "src", "DocxLinter.App", "Assets", "app.png");
        Assert.True(File.Exists(icoPath), $"Icon not found at {icoPath}");
        Assert.True(File.Exists(pngPath), $"PNG icon not found at {pngPath}");

        var bytes = File.ReadAllBytes(icoPath);
        Assert.True(bytes.Length > 6 + 16 * 6);

        ushort reserved = BitConverter.ToUInt16(bytes, 0);
        ushort type = BitConverter.ToUInt16(bytes, 2);
        ushort count = BitConverter.ToUInt16(bytes, 4);
        Assert.Equal(0, reserved);
        Assert.Equal(1, type);
        Assert.Equal(6, count);

        var sizes = new HashSet<int>();
        for (int i = 0; i < count; i++)
        {
            int entryOffset = 6 + i * 16;
            int w = bytes[entryOffset] == 0 ? 256 : bytes[entryOffset];
            uint sizeInBytes = BitConverter.ToUInt32(bytes, entryOffset + 8);
            uint dataOffset = BitConverter.ToUInt32(bytes, entryOffset + 12);
            sizes.Add(w);
            Assert.True(sizeInBytes > 0);
            Assert.True(dataOffset + sizeInBytes <= (uint)bytes.Length);
        }

        Assert.Contains(16, sizes);
        Assert.Contains(32, sizes);
        Assert.Contains(48, sizes);
        Assert.Contains(256, sizes);

        var csprojText = File.ReadAllText(Path.Combine(root, "src", "DocxLinter.App", "DocxLinter.App.csproj"));
        Assert.Contains("<ApplicationIcon>Assets\\app.ico</ApplicationIcon>", csprojText);
    }

    [Fact]
    public void RebrandAndThirdPartyNotices_AreConsistent()
    {
        var root = FindRepoRoot();
        var noticesPath = Path.Combine(root, "docs", "THIRD_PARTY_NOTICES.md");
        Assert.True(File.Exists(noticesPath), $"Missing {noticesPath}");
        var notices = File.ReadAllText(noticesPath);
        Assert.Contains("MIT License", notices);

        string[] filesToCheck =
        [
            Path.Combine(root, "README.md"),
            Path.Combine(root, "docs", "USER_MANUAL.md"),
            Path.Combine(root, ".vscode", "launch.json"),
            Path.Combine(root, "mk_single_exe.bat"),
            Path.Combine(root, "src", "DocxLinter.App", "DocxLinter.App.csproj"),
            Path.Combine(root, "src", "DocxLinter.App", "Views", "MainWindow.xaml"),
            Path.Combine(root, "src", "DocxLinter.App", "Views", "MainWindow.xaml.cs"),
            Path.Combine(root, "src", "DocxLinter.App", "Views", "HelpWindow.xaml"),
            Path.Combine(root, "src", "DocxLinter.Cli", "Program.cs")
        ];

        foreach (var file in filesToCheck)
        {
            var text = File.ReadAllText(file);
            Assert.DoesNotContain("WordStyleCleaner", text, StringComparison.Ordinal);
        }

        Assert.False(File.Exists(Path.Combine(root, "src", "DocxLinter.Core", "Services", "SampleDocumentGenerator.cs")));
        Assert.DoesNotContain("GenerateSampleCommand", File.ReadAllText(Path.Combine(root, "src", "DocxLinter.App", "Views", "MainWindow.xaml")), StringComparison.Ordinal);
        Assert.DoesNotContain("generate-sample", File.ReadAllText(Path.Combine(root, "src", "DocxLinter.Cli", "Program.cs")), StringComparison.Ordinal);
        Assert.DoesNotContain("サンプル生成", File.ReadAllText(Path.Combine(root, "docs", "USER_MANUAL.md")), StringComparison.Ordinal);
        Assert.DoesNotContain("generate-sample", File.ReadAllText(Path.Combine(root, "README.md")), StringComparison.Ordinal);
    }
}
