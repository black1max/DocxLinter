using System.Globalization;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxLinter.Core.Models;

namespace DocxLinter.Core.Engine;

public sealed class NumberingLevelInfo
{
    public int NumId { get; init; }
    public int Ilvl { get; init; }
    public bool IsBullet { get; init; }
    public string NumberFormat { get; init; } = "decimal";
    public string LevelText { get; init; } = "";
    public int StartValue { get; init; } = 1;
    public int? LeftTwips { get; init; }
    public int? HangingTwips { get; init; }
    public int? FirstLineTwips { get; init; }
    public int? TabStopTwips { get; init; }
}

public sealed class NumberingResolver
{
    private readonly Dictionary<int, int> _numToAbstract = [];
    private readonly Dictionary<(int AbstractNumId, int Ilvl), NumberingLevelInfo> _abstractLevels = [];
    private readonly Dictionary<(int NumId, int Ilvl), NumberingLevelInfo> _overrideLevels = [];
    private readonly Dictionary<(int NumId, int Ilvl), int> _counters = [];

    public NumberingResolver(MainDocumentPart? mainPart)
    {
        var numbering = mainPart?.NumberingDefinitionsPart?.Numbering;
        if (numbering is null) return;

        foreach (var abs in numbering.Elements<AbstractNum>())
        {
            if (abs.AbstractNumberId?.Value is not int absId) continue;
            foreach (var lvl in abs.Elements<Level>())
            {
                if (lvl.LevelIndex?.Value is not int ilvl) continue;
                _abstractLevels[(absId, ilvl)] = ParseLevel(0, ilvl, lvl);
            }
        }

        foreach (var inst in numbering.Elements<NumberingInstance>())
        {
            if (inst.NumberID?.Value is not int numId) continue;
            if (inst.AbstractNumId?.Val?.Value is int absId)
            {
                _numToAbstract[numId] = absId;
            }

            foreach (var ovr in inst.Elements<LevelOverride>())
            {
                if (ovr.LevelIndex?.Value is int ilvl && ovr.Level is not null)
                {
                    _overrideLevels[(numId, ilvl)] = ParseLevel(numId, ilvl, ovr.Level);
                }
            }
        }
    }

    public bool HasNumberingPart => _numToAbstract.Count > 0;

    public NumberingLevelInfo? ResolveLevel(int numId, int ilvl)
    {
        if (_overrideLevels.TryGetValue((numId, ilvl), out var ovr))
            return ovr;

        if (_numToAbstract.TryGetValue(numId, out var absId) &&
            _abstractLevels.TryGetValue((absId, ilvl), out var abs))
        {
            return new NumberingLevelInfo
            {
                NumId = numId,
                Ilvl = ilvl,
                IsBullet = abs.IsBullet,
                NumberFormat = abs.NumberFormat,
                LevelText = abs.LevelText,
                StartValue = abs.StartValue,
                LeftTwips = abs.LeftTwips,
                HangingTwips = abs.HangingTwips,
                FirstLineTwips = abs.FirstLineTwips,
                TabStopTwips = abs.TabStopTwips
            };
        }

        return null;
    }

    public IEnumerable<int> GetAllBulletNumIds()
    {
        var result = new HashSet<int>();
        foreach (var (numId, absId) in _numToAbstract)
        {
            if (_abstractLevels.TryGetValue((absId, 0), out var lvl) && lvl.IsBullet)
            {
                result.Add(numId);
            }
        }
        return result;
    }

    public int? FindPrimaryBulletNumId()
    {
        foreach (var numId in GetAllBulletNumIds().OrderBy(x => x))
        {
            return numId;
        }
        return null;
    }

    public void ResetCounters() => _counters.Clear();

    public string AdvanceCounterAndFormat(int numId, int ilvl)
    {
        var info = ResolveLevel(numId, ilvl);
        if (info is null || info.IsBullet) return "";

        var key = (numId, ilvl);
        if (!_counters.TryGetValue(key, out var current))
        {
            current = info.StartValue;
        }
        else
        {
            current++;
        }
        _counters[key] = current;

        // Reset deeper levels for same numId
        foreach (var k in _counters.Keys.Where(k => k.NumId == numId && k.Ilvl > ilvl).ToList())
        {
            _counters.Remove(k);
        }

        return current.ToString(CultureInfo.InvariantCulture);
    }

    private static NumberingLevelInfo ParseLevel(int numId, int ilvl, Level lvl)
    {
        var fmt = lvl.NumberingFormat?.Val?.Value;
        string fmtStr = fmt?.ToString() ?? "decimal";
        bool isBullet = fmt == NumberFormatValues.Bullet ||
                        string.Equals(fmtStr, "bullet", StringComparison.OrdinalIgnoreCase);

        int start = lvl.StartNumberingValue?.Val?.Value ?? 1;
        string lvlText = lvl.LevelText?.Val?.Value ?? "";

        int? left = null, hanging = null, firstLine = null, tabPos = null;
        var ind = lvl.PreviousParagraphProperties?.Indentation;
        if (ind is not null)
        {
            if (int.TryParse(ind.Left?.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var l)) left = l;
            if (int.TryParse(ind.Hanging?.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var h)) hanging = h;
            if (int.TryParse(ind.FirstLine?.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var f)) firstLine = f;
        }

        var tab = lvl.PreviousParagraphProperties?.Tabs?.Elements<TabStop>().FirstOrDefault();
        if (tab?.Position?.Value is int tp)
        {
            tabPos = tp;
        }

        return new NumberingLevelInfo
        {
            NumId = numId,
            Ilvl = ilvl,
            IsBullet = isBullet,
            NumberFormat = fmtStr,
            LevelText = lvlText,
            StartValue = start,
            LeftTwips = left,
            HangingTwips = hanging,
            FirstLineTwips = firstLine,
            TabStopTwips = tabPos
        };
    }
}
