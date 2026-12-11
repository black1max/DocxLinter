using System.Collections.ObjectModel;
using System.IO;
using System.Windows;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using DocxLinter.App.Interop;
using DocxLinter.Core.Models;
using DocxLinter.Core.Services;
using Microsoft.Win32;

namespace DocxLinter.App.ViewModels;

public sealed class RulePresetChoice
{
    public string DisplayName { get; init; } = "";
    public string? FilePath { get; init; }
    public LinterProfile? LoadedProfile { get; init; }
    public override string ToString() => DisplayName;
}

public sealed class OutputModeChoice
{
    public string DisplayName { get; init; } = "";
    public OutputMode Mode { get; init; }
    public ReportFormat ReportFormat { get; init; } = ReportFormat.Csv;
    public override string ToString() => DisplayName;
}

public sealed partial class MainViewModel : ObservableObject
{
    private readonly AnalysisOrchestrator _orchestrator = new();
    private readonly WordComInteropService _wordCom = new();
    private readonly Dictionary<string, AnalysisResult> _resultsByFile = new(StringComparer.OrdinalIgnoreCase);

    public ObservableCollection<string> LoadedFiles { get; } = [];
    public ObservableCollection<RulePresetChoice> RulePresets { get; } = [];
    public ObservableCollection<OutputModeChoice> OutputModes { get; } = [];
    public ObservableCollection<OutlineNodeViewModel> OutlineNodes { get; } = [];
    public ObservableCollection<DiagnosticItemViewModel> FilteredDiagnostics { get; } = [];
    public ObservableCollection<string> RuleIdsInResult { get; } = [];

    [ObservableProperty]
    private string? _selectedFile;

    [ObservableProperty]
    private RulePresetChoice? _selectedPreset;

    [ObservableProperty]
    private OutputModeChoice? _selectedOutputMode;

    [ObservableProperty]
    private DiagnosticItemViewModel? _selectedDiagnostic;

    [ObservableProperty]
    private OutlineNodeViewModel? _selectedOutlineNode;

    [ObservableProperty]
    private string _selectedRuleFilter = "すべて";

    [ObservableProperty]
    private bool _ignoreTables = true;

    [ObservableProperty]
    private bool _ignoreHeadersAndFooters = true;

    [ObservableProperty]
    private bool _protectDrawingIndent = true;

    [ObservableProperty]
    private bool _useWordComPageNumbers;

    [ObservableProperty]
    private bool _enableHierarchicalBodyIndent;

    [ObservableProperty]
    private bool _autoFixHeadingStyles;

    [ObservableProperty]
    private bool _isBusy;

    [ObservableProperty]
    private bool _isRibbonExpanded = true;

    [ObservableProperty]
    private bool _isOutlinePaneVisible = true;

    [ObservableProperty]
    private bool _isDetailPaneVisible = true;

    [ObservableProperty]
    private string? _lastOutputPath;

    [ObservableProperty]
    private string? _lastAuditLogPath;

    [ObservableProperty]
    private string _statusText = "ステータス: 待機中 (.docx ファイルをドラッグ＆ドロップまたは「ファイル追加」してください)";

    public event Action<IReadOnlyList<WriteResult>>? OutputCompleted;
    public event Action<string>? RequestOpenAuditLog;

    public bool HasSelectedFile => !string.IsNullOrEmpty(SelectedFile);
    public bool HasLoadedFiles => LoadedFiles.Count > 0;
    public bool IsWordComAvailable => _wordCom.IsWordInstalled;

    public MainViewModel()
    {
        LoadedFiles.CollectionChanged += (_, _) =>
        {
            OnPropertyChanged(nameof(HasLoadedFiles));
            CloseAllFilesCommand.NotifyCanExecuteChanged();
        };
        LoadBuiltInPresets();
        OutputModes.Add(new OutputModeChoice { DisplayName = "クリーン整形出力 (.docx)", Mode = OutputMode.Clean });
        OutputModes.Add(new OutputModeChoice { DisplayName = "変更履歴付き出力 (Track Changes)", Mode = OutputMode.TrackChanges });
        OutputModes.Add(new OutputModeChoice { DisplayName = "コメント指摘のみ出力 (非改変)", Mode = OutputMode.CommentsOnly });
        OutputModes.Add(new OutputModeChoice { DisplayName = "診断レポート出力 (CSV)", Mode = OutputMode.ReportOnly, ReportFormat = ReportFormat.Csv });
        OutputModes.Add(new OutputModeChoice { DisplayName = "診断レポート出力 (HTML)", Mode = OutputMode.ReportOnly, ReportFormat = ReportFormat.Html });
        OutputModes.Add(new OutputModeChoice { DisplayName = "診断レポート出力 (JSON)", Mode = OutputMode.ReportOnly, ReportFormat = ReportFormat.Json });
        SelectedOutputMode = OutputModes[0];
    }

    partial void OnSelectedFileChanged(string? value)
    {
        OnPropertyChanged(nameof(HasSelectedFile));
        CloseSelectedFileCommand.NotifyCanExecuteChanged();
        RefreshViewForSelectedFile();
    }

    partial void OnIsBusyChanged(bool value)
    {
        CloseSelectedFileCommand.NotifyCanExecuteChanged();
        CloseAllFilesCommand.NotifyCanExecuteChanged();
    }

    partial void OnSelectedPresetChanged(RulePresetChoice? value)
    {
        if (value is null) return;
        var profile = GetActiveProfile();
        IgnoreTables = profile.Options.IgnoreTables;
        IgnoreHeadersAndFooters = profile.Options.IgnoreHeadersAndFooters;
        ProtectDrawingIndent = profile.Options.ProtectParagraphsWithDrawingsFromBodyIndent;
        EnableHierarchicalBodyIndent = profile.Rules.HierarchicalBody.Enabled;
        AutoFixHeadingStyles = profile.Rules.StyleCleanup.AutoFixPseudoHeadings ||
                               profile.Rules.Structure.AutoFixHeadingLevelSkip;
    }

    partial void OnSelectedOutlineNodeChanged(OutlineNodeViewModel? value)
    {
        ApplyFilters();
    }

    partial void OnSelectedRuleFilterChanged(string value)
    {
        ApplyFilters();
    }

    private void LoadBuiltInPresets()
    {
        var presetDir = Services.AppPaths.ResolveSubPath("presets");
        if (Directory.Exists(presetDir))
        {
            foreach (var file in Directory.GetFiles(presetDir, "*.json").OrderBy(f => f))
            {
                try
                {
                    var p = LinterProfile.LoadFromFile(file);
                    RulePresets.Add(new RulePresetChoice
                    {
                        DisplayName = p.ProfileName,
                        FilePath = file,
                        LoadedProfile = p
                    });
                }
                catch { }
            }
        }

        if (RulePresets.Count == 0)
        {
            var def = LinterProfile.CreateDefault();
            RulePresets.Add(new RulePresetChoice { DisplayName = def.ProfileName, LoadedProfile = def });
        }
        SelectedPreset = RulePresets[0];
    }

    public LinterProfile GetActiveProfileForEditor() => GetActiveProfile();

    public void ApplyEditedProfile(LinterProfile edited)
    {
        var choice = new RulePresetChoice
        {
            DisplayName = $"{edited.ProfileName} (カスタム)",
            LoadedProfile = edited
        };
        RulePresets.Add(choice);
        SelectedPreset = choice;
        StatusText = $"ステータス: カスタムルール「{edited.ProfileName}」を適用しました。";
        if (LoadedFiles.Count > 0)
        {
            _ = AnalyzeAllAsync();
        }
    }

    public void ApplyPreferences(Services.UserPreferences prefs)
    {
        if (!string.IsNullOrEmpty(prefs.SelectedPresetName))
        {
            var match = RulePresets.FirstOrDefault(p =>
                string.Equals(p.DisplayName, prefs.SelectedPresetName, StringComparison.Ordinal));
            if (match is not null) SelectedPreset = match;
        }
        if (prefs.SelectedOutputModeIndex >= 0 && prefs.SelectedOutputModeIndex < OutputModes.Count)
        {
            SelectedOutputMode = OutputModes[prefs.SelectedOutputModeIndex];
        }
        IgnoreTables = prefs.IgnoreTables;
        IgnoreHeadersAndFooters = prefs.IgnoreHeadersAndFooters;
        ProtectDrawingIndent = prefs.ProtectDrawingIndent;
        UseWordComPageNumbers = prefs.UseWordComPageNumbers;
        EnableHierarchicalBodyIndent = prefs.EnableHierarchicalBodyIndent;
        AutoFixHeadingStyles = prefs.AutoFixHeadingStyles;
        IsRibbonExpanded = prefs.IsRibbonExpanded;
        IsOutlinePaneVisible = prefs.IsOutlinePaneVisible;
        IsDetailPaneVisible = prefs.IsDetailPaneVisible;
    }

    public Services.UserPreferences CapturePreferences() => new()
    {
        SelectedPresetName = SelectedPreset?.DisplayName,
        SelectedOutputModeIndex = SelectedOutputMode is not null ? OutputModes.IndexOf(SelectedOutputMode) : 0,
        IgnoreTables = IgnoreTables,
        IgnoreHeadersAndFooters = IgnoreHeadersAndFooters,
        ProtectDrawingIndent = ProtectDrawingIndent,
        UseWordComPageNumbers = UseWordComPageNumbers,
        EnableHierarchicalBodyIndent = EnableHierarchicalBodyIndent,
        AutoFixHeadingStyles = AutoFixHeadingStyles,
        IsRibbonExpanded = IsRibbonExpanded,
        IsOutlinePaneVisible = IsOutlinePaneVisible,
        IsDetailPaneVisible = IsDetailPaneVisible
    };

    private LinterProfile GetActiveProfile()
    {
        LinterProfile profile;
        if (SelectedPreset?.FilePath is not null && File.Exists(SelectedPreset.FilePath))
            profile = LinterProfile.LoadFromFile(SelectedPreset.FilePath);
        else if (SelectedPreset?.LoadedProfile is not null)
            profile = LinterProfile.FromJson(SelectedPreset.LoadedProfile.ToJson());
        else
            profile = LinterProfile.CreateDefault();

        profile.Options.IgnoreTables = IgnoreTables;
        profile.Options.IgnoreHeadersAndFooters = IgnoreHeadersAndFooters;
        profile.Options.ProtectParagraphsWithDrawingsFromBodyIndent = ProtectDrawingIndent;
        profile.Rules.HierarchicalBody.Enabled = EnableHierarchicalBodyIndent;
        if (AutoFixHeadingStyles)
        {
            profile.Rules.StyleCleanup.AutoFixPseudoHeadings = true;
            profile.Rules.Structure.AutoFixHeadingLevelSkip = true;
            profile.Rules.Structure.AutoFixHeadingNumberStyleMismatch = true;
        }
        return profile;
    }

    public void AddFilesFromPaths(IEnumerable<string> paths)
    {
        var added = new List<string>();
        foreach (var path in paths)
        {
            if (File.Exists(path) && path.EndsWith(".docx", StringComparison.OrdinalIgnoreCase) &&
                !Path.GetFileName(path).StartsWith("~$", StringComparison.Ordinal))
            {
                if (!LoadedFiles.Contains(path))
                {
                    LoadedFiles.Add(path);
                    added.Add(path);
                }
            }
            else if (Directory.Exists(path))
            {
                foreach (var f in Directory.GetFiles(path, "*.docx", SearchOption.TopDirectoryOnly))
                {
                    if (!Path.GetFileName(f).StartsWith("~$", StringComparison.Ordinal) && !LoadedFiles.Contains(f))
                    {
                        LoadedFiles.Add(f);
                        added.Add(f);
                    }
                }
            }
        }

        if (added.Count > 0)
        {
            SelectedFile ??= added[0];
            _ = AnalyzeAllAsync();
        }
    }

    [RelayCommand]
    private void AddFiles()
    {
        var dlg = new OpenFileDialog
        {
            Filter = "Word 文書 (*.docx)|*.docx",
            Multiselect = true,
            Title = "解析する Word 文書を選択"
        };
        if (dlg.ShowDialog() == true)
        {
            AddFilesFromPaths(dlg.FileNames);
        }
    }

    [RelayCommand]
    private void AddFolder()
    {
        var dlg = new OpenFolderDialog
        {
            Title = "解析する Word 文書 (.docx) を含むフォルダーを選択"
        };
        if (dlg.ShowDialog() == true)
        {
            AddFilesFromPaths([dlg.FolderName]);
        }
    }

    private bool CanCloseSelectedFile() => !string.IsNullOrEmpty(SelectedFile) && !IsBusy;

    [RelayCommand(CanExecute = nameof(CanCloseSelectedFile))]
    private void CloseSelectedFile()
    {
        if (string.IsNullOrEmpty(SelectedFile)) return;

        var closing = SelectedFile;
        int idx = LoadedFiles.IndexOf(closing);
        _resultsByFile.Remove(closing);
        LoadedFiles.Remove(closing);

        if (LoadedFiles.Count > 0)
        {
            int nextIdx = Math.Clamp(idx, 0, LoadedFiles.Count - 1);
            SelectedFile = LoadedFiles[nextIdx];
        }
        else
        {
            ResetToEmptyWorkspace();
        }
    }

    private bool CanCloseAllFiles() => LoadedFiles.Count > 0 && !IsBusy;

    [RelayCommand(CanExecute = nameof(CanCloseAllFiles))]
    private void CloseAllFiles()
    {
        _resultsByFile.Clear();
        LoadedFiles.Clear();
        ResetToEmptyWorkspace();
    }

    private void ResetToEmptyWorkspace()
    {
        SelectedFile = null;
        OutlineNodes.Clear();
        FilteredDiagnostics.Clear();
        RuleIdsInResult.Clear();
        RuleIdsInResult.Add("すべて");
        SelectedDiagnostic = null;
        SelectedOutlineNode = null;
        SelectedRuleFilter = "すべて";
        StatusText = "ステータス: 待機中 (.docx ファイルをドラッグ＆ドロップまたは「ファイル追加」してください)";
    }

    [RelayCommand]
    private void LoadRuleJson()
    {
        var dlg = new OpenFileDialog
        {
            Filter = "ルール定義 JSON (*.json)|*.json",
            Title = "校正ルール JSON を読み込む"
        };
        if (dlg.ShowDialog() == true)
        {
            var p = LinterProfile.LoadFromFile(dlg.FileName);
            var choice = new RulePresetChoice { DisplayName = p.ProfileName, FilePath = dlg.FileName, LoadedProfile = p };
            RulePresets.Add(choice);
            SelectedPreset = choice;
        }
    }

    [RelayCommand]
    private void ImportTemplate()
    {
        var dlg = new OpenFileDialog
        {
            Filter = "Word テンプレート / 基準文書 (*.dotx;*.docx)|*.dotx;*.docx",
            Title = "基準テンプレートからルールを抽出"
        };
        if (dlg.ShowDialog() == true)
        {
            var p = TemplateRuleImporter.ImportFromTemplate(dlg.FileName);
            var choice = new RulePresetChoice { DisplayName = p.ProfileName, LoadedProfile = p };
            RulePresets.Add(choice);
            SelectedPreset = choice;
            StatusText = $"ステータス: テンプレート '{Path.GetFileName(dlg.FileName)}' からルールを取り込みました。";
        }
    }

    [RelayCommand]
    private void SaveCurrentRuleJson()
    {
        var dlg = new SaveFileDialog
        {
            Filter = "ルール定義 JSON (*.json)|*.json",
            FileName = "custom-rule.json",
            Title = "現在の校正ルールを JSON として保存"
        };
        if (dlg.ShowDialog() == true)
        {
            GetActiveProfile().SaveToFile(dlg.FileName);
            StatusText = $"ステータス: ルール定義を '{Path.GetFileName(dlg.FileName)}' に保存しました。";
        }
    }

    [RelayCommand]
    private void SelectOutputMode(string? modeKey)
    {
        if (string.IsNullOrWhiteSpace(modeKey)) return;
        OutputModeChoice? target = modeKey switch
        {
            "Clean" => OutputModes.FirstOrDefault(m => m.Mode == OutputMode.Clean),
            "TrackChanges" => OutputModes.FirstOrDefault(m => m.Mode == OutputMode.TrackChanges),
            "CommentsOnly" => OutputModes.FirstOrDefault(m => m.Mode == OutputMode.CommentsOnly),
            "Csv" => OutputModes.FirstOrDefault(m => m.Mode == OutputMode.ReportOnly && m.ReportFormat == ReportFormat.Csv),
            "Html" => OutputModes.FirstOrDefault(m => m.Mode == OutputMode.ReportOnly && m.ReportFormat == ReportFormat.Html),
            "Json" => OutputModes.FirstOrDefault(m => m.Mode == OutputMode.ReportOnly && m.ReportFormat == ReportFormat.Json),
            _ => null
        };

        if (target is not null)
        {
            SelectedOutputMode = target;
            StatusText = $"ステータス: 出力モードを「{target.DisplayName}」に切り替えました。";
        }
    }

    [RelayCommand]
    private void ToggleRibbon()
    {
        IsRibbonExpanded = !IsRibbonExpanded;
    }

    [RelayCommand]
    private async Task AnalyzeAllAsync()
    {
        if (LoadedFiles.Count == 0)
        {
            StatusText = "ステータス: 解析対象の .docx ファイルを追加してください。";
            return;
        }

        IsBusy = true;
        StatusText = "ステータス: 解析を実行中...";
        try
        {
            var profile = GetActiveProfile();
            var files = LoadedFiles.ToList();
            bool useCom = UseWordComPageNumbers && _wordCom.IsWordInstalled;

            await Task.Run(() =>
            {
                foreach (var file in files)
                {
                    var res = _orchestrator.AnalyzeFile(file, profile);
                    if (useCom)
                    {
                        try
                        {
                            var pageMap = _wordCom.GetParagraphPageNumbers(file);
                            foreach (var d in res.Diagnostics)
                            {
                                if (d.PartLocation == "Body" && pageMap.TryGetValue(d.ParagraphIndex, out var pg))
                                    d.PageNumber = pg;
                            }
                        }
                        catch { }
                    }
                    _resultsByFile[file] = res;
                }
            });

            RefreshViewForSelectedFile();
        }
        catch (Exception ex)
        {
            StatusText = $"ステータス: 解析エラー - {ex.Message}";
        }
        finally
        {
            IsBusy = false;
        }
    }

    [RelayCommand]
    private async Task ExecuteOutputAsync()
    {
        if (LoadedFiles.Count == 0 || SelectedOutputMode is null) return;

        if (_resultsByFile.Count == 0)
        {
            await AnalyzeAllAsync();
        }

        IsBusy = true;
        try
        {
            var profile = GetActiveProfile();
            var modeChoice = SelectedOutputMode;
            var targetFiles = SelectedFile is not null && _resultsByFile.ContainsKey(SelectedFile) && LoadedFiles.Count == 1
                ? [SelectedFile]
                : LoadedFiles.Where(f => _resultsByFile.ContainsKey(f)).ToList();

            var outputs = new List<WriteResult>();
            await Task.Run(() =>
            {
                foreach (var file in targetFiles)
                {
                    var analysis = _resultsByFile[file];
                    var opts = new OutputOptions
                    {
                        Mode = modeChoice.Mode,
                        ReportFormat = modeChoice.ReportFormat,
                        WriteAuditLog = true
                    };
                    outputs.Add(_orchestrator.ApplyAndWrite(file, analysis, profile, opts));
                }
            });

            if (outputs.Count == 1)
            {
                var r = outputs[0];
                LastOutputPath = r.OutputPath;
                LastAuditLogPath = r.AuditLogPath;
                StatusText = $"ステータス: 出力完了 -> {Path.GetFileName(r.OutputPath)} (適用 {r.AppliedCount} 件 / XML検証エラー {r.ValidationErrorCount} 件)";
            }
            else if (outputs.Count > 1)
            {
                LastOutputPath = outputs[0].OutputPath;
                LastAuditLogPath = outputs.FirstOrDefault(o => !string.IsNullOrEmpty(o.AuditLogPath))?.AuditLogPath;
                StatusText = $"ステータス: {outputs.Count} ファイルの一括出力が完了しました。";
            }

            if (outputs.Count > 0)
            {
                OutputCompleted?.Invoke(outputs);
            }
        }
        catch (Exception ex)
        {
            StatusText = $"ステータス: 出力エラー - {ex.Message}";
            MessageBox.Show($"出力中にエラーが発生しました:\n{ex.Message}", "エラー", MessageBoxButton.OK, MessageBoxImage.Error);
        }
        finally
        {
            IsBusy = false;
        }
    }

    [RelayCommand]
    private void OpenLastAuditLog()
    {
        if (string.IsNullOrEmpty(LastAuditLogPath) || !File.Exists(LastAuditLogPath))
        {
            StatusText = "ステータス: まだ監査ログがありません。";
            return;
        }
        RequestOpenAuditLog?.Invoke(LastAuditLogPath);
    }

    [RelayCommand]
    private void OpenLastOutputFolder()
    {
        if (string.IsNullOrEmpty(LastOutputPath))
        {
            StatusText = "ステータス: まだ出力ファイルがありません。";
            return;
        }
        if (File.Exists(LastOutputPath))
        {
            System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo("explorer.exe", $"/select,\"{LastOutputPath}\"") { UseShellExecute = true });
        }
        else
        {
            var dir = Path.GetDirectoryName(LastOutputPath);
            if (!string.IsNullOrEmpty(dir) && Directory.Exists(dir))
            {
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(dir) { UseShellExecute = true });
            }
        }
    }

    [RelayCommand]
    private void SelectAllDiagnostics()
    {
        foreach (var d in FilteredDiagnostics)
        {
            if (d.CanAutoFix) d.IsSelected = true;
        }
    }

    [RelayCommand]
    private void DeselectAllDiagnostics()
    {
        foreach (var d in FilteredDiagnostics)
        {
            d.IsSelected = false;
        }
    }

    [RelayCommand]
    private void ResetOutlineFilter()
    {
        SelectedOutlineNode = null;
        SelectedRuleFilter = "すべて";
    }

    [RelayCommand]
    private void OpenInWord(DiagnosticItemViewModel? item)
    {
        var target = item ?? SelectedDiagnostic;
        if (target is null || string.IsNullOrEmpty(SelectedFile)) return;
        if (target.ParagraphIndex <= 0)
        {
            StatusText = "ステータス: スタイル定義レベルの項目は特定段落へのジャンプ対象外です。";
            return;
        }

        try
        {
            _wordCom.OpenAndJumpToParagraph(SelectedFile, target.ParagraphIndex);
            StatusText = $"ステータス: Wordで {target.LocationLabel} を開きました。";
        }
        catch (Exception ex)
        {
            MessageBox.Show(ex.Message, "Word COM 連携", MessageBoxButton.OK, MessageBoxImage.Information);
        }
    }

    private void RefreshViewForSelectedFile()
    {
        OutlineNodes.Clear();
        FilteredDiagnostics.Clear();
        RuleIdsInResult.Clear();
        RuleIdsInResult.Add("すべて");

        if (SelectedFile is null || !_resultsByFile.TryGetValue(SelectedFile, out var res))
        {
            return;
        }

        foreach (var node in res.OutlineNodes)
        {
            OutlineNodes.Add(new OutlineNodeViewModel(node));
        }

        foreach (var rid in res.Diagnostics.Select(d => d.RuleId).Distinct().OrderBy(x => x))
        {
            RuleIdsInResult.Add(rid);
        }

        ApplyFilters();

        StatusText = $"ステータス: 解析完了 (全{res.TotalParagraphs}段落 / 図{res.TotalFigures}点 / 表{res.TotalTables}点 / 違反{res.TotalViolations}件 / 自動修正可能{res.AutoFixableCount}件) [{res.ElapsedMilliseconds} ms]";
    }

    private void ApplyFilters()
    {
        FilteredDiagnostics.Clear();
        if (SelectedFile is null || !_resultsByFile.TryGetValue(SelectedFile, out var res))
            return;

        IEnumerable<DiagnosticItem> query = res.Diagnostics;

        if (!string.IsNullOrEmpty(SelectedRuleFilter) && SelectedRuleFilter != "すべて")
        {
            query = query.Where(d => d.RuleId == SelectedRuleFilter);
        }

        if (SelectedOutlineNode is not null && SelectedOutlineNode.ParagraphIndex > 0)
        {
            int targetIdx = SelectedOutlineNode.ParagraphIndex;
            query = query.Where(d => d.ParagraphIndex >= targetIdx);
        }

        foreach (var d in query)
        {
            FilteredDiagnostics.Add(new DiagnosticItemViewModel(d));
        }

        SelectedDiagnostic = FilteredDiagnostics.FirstOrDefault();
    }
}
