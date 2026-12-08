using System.IO;
using System.Text.Json;

namespace DocxLinter.App.Services;

public sealed class UserPreferences
{
    public string? SelectedPresetName { get; set; }
    public int SelectedOutputModeIndex { get; set; }
    public bool IgnoreTables { get; set; } = true;
    public bool IgnoreHeadersAndFooters { get; set; } = true;
    public bool ProtectDrawingIndent { get; set; } = true;
    public bool UseWordComPageNumbers { get; set; }
    public bool EnableHierarchicalBodyIndent { get; set; }
    public bool AutoFixHeadingStyles { get; set; }
    public bool IsRibbonExpanded { get; set; } = true;
    public bool IsOutlinePaneVisible { get; set; } = true;
    public bool IsDetailPaneVisible { get; set; } = true;
    public double WindowWidth { get; set; } = 1280;
    public double WindowHeight { get; set; } = 820;
    public bool IsMaximized { get; set; }
}

public static class UserPreferencesService
{
    private static readonly JsonSerializerOptions JsonOptions = new()
    {
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        WriteIndented = true
    };

    private static string GetPreferencesPath() =>
        Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "DocxLinter",
            "user_preferences.json");

    public static UserPreferences Load()
    {
        try
        {
            var path = GetPreferencesPath();
            if (!File.Exists(path)) return new UserPreferences();
            var json = File.ReadAllText(path);
            return JsonSerializer.Deserialize<UserPreferences>(json, JsonOptions) ?? new UserPreferences();
        }
        catch
        {
            return new UserPreferences();
        }
    }

    public static void Save(UserPreferences prefs)
    {
        try
        {
            var path = GetPreferencesPath();
            var dir = Path.GetDirectoryName(path);
            if (!string.IsNullOrWhiteSpace(dir))
                Directory.CreateDirectory(dir);
            File.WriteAllText(path, JsonSerializer.Serialize(prefs, JsonOptions));
        }
        catch
        {
            // Ignore IO errors on preferences save
        }
    }
}
