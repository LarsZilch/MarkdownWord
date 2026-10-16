using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace MarkdownWord.Core.Export;

/// <summary>Resolves style inheritance (basedOn chains) of a document's style sheet.</summary>
internal sealed class StyleSheet
{
    private readonly Dictionary<string, Style> _byId = new(StringComparer.Ordinal);
    private readonly string? _defaultParagraphId;

    public StyleSheet(MainDocumentPart main)
    {
        var styles = main.StyleDefinitionsPart?.Styles;
        if (styles == null)
            return;
        foreach (var s in styles.Elements<Style>())
        {
            if (s.StyleId?.Value is { } id)
                _byId.TryAdd(id, s);
            if (s.Type?.Value == StyleValues.Paragraph && s.Default?.Value == true)
                _defaultParagraphId = s.StyleId?.Value;
        }
    }

    public string? ParagraphStyleId(Paragraph p) =>
        p.ParagraphProperties?.ParagraphStyleId?.Val?.Value ?? _defaultParagraphId;

    public IEnumerable<Style> Chain(string? id)
    {
        var seen = new HashSet<string>();
        while (id != null && seen.Add(id) && _byId.TryGetValue(id, out var s))
        {
            yield return s;
            id = s.BasedOn?.Val?.Value;
        }
    }

    /// <summary>True if the style or any style it is based on has one of the given names.</summary>
    public bool Is(string? id, params string[] names)
    {
        foreach (var s in Chain(id))
        {
            string? name = s.StyleName?.Val?.Value;
            if (name == null)
                continue;
            foreach (var n in names)
            {
                if (string.Equals(name, n, StringComparison.OrdinalIgnoreCase))
                    return true;
            }
        }
        return false;
    }

    public int? OutlineLevel(string? id)
    {
        foreach (var s in Chain(id))
        {
            if (s.StyleParagraphProperties?.OutlineLevel?.Val?.Value is int lvl)
                return lvl;
        }
        return null;
    }

    public NumberingProperties? Numbering(string? id)
    {
        foreach (var s in Chain(id))
        {
            if (s.StyleParagraphProperties?.NumberingProperties is { } np)
                return np;
        }
        return null;
    }

    public int? IndentLeft(string? id)
    {
        foreach (var s in Chain(id))
        {
            if (WordUtil.IndentLeft(s.StyleParagraphProperties?.Indentation) is int v)
                return v;
        }
        return null;
    }

    public T? RunProperty<T>(string? charStyleId) where T : OpenXmlElement
    {
        foreach (var s in Chain(charStyleId))
        {
            if (s.StyleRunProperties?.GetFirstChild<T>() is { } e)
                return e;
        }
        return null;
    }

    public string? FindIdByName(string name) =>
        _byId.Values.FirstOrDefault(s => string.Equals(s.StyleName?.Val?.Value, name, StringComparison.OrdinalIgnoreCase))?.StyleId?.Value;

    public Style? Get(string id) => _byId.TryGetValue(id, out var s) ? s : null;
}

internal readonly record struct LevelInfo(bool Bullet, int Start, int IndentLeft);

/// <summary>Resolves w:num / w:abstractNum definitions.</summary>
internal sealed class NumberingInfo
{
    private readonly Dictionary<int, NumberingInstance> _nums = new();
    private readonly Dictionary<int, AbstractNum> _abstracts = new();
    private readonly StyleSheet _styles;

    public NumberingInfo(MainDocumentPart main, StyleSheet styles)
    {
        _styles = styles;
        var numbering = main.NumberingDefinitionsPart?.Numbering;
        if (numbering == null)
            return;
        foreach (var a in numbering.Elements<AbstractNum>())
        {
            if (a.AbstractNumberId?.Value is int id)
                _abstracts.TryAdd(id, a);
        }
        foreach (var n in numbering.Elements<NumberingInstance>())
        {
            if (n.NumberID?.Value is int id)
                _nums.TryAdd(id, n);
        }
    }

    public LevelInfo? Get(int numId, int ilvl, int depth = 0)
    {
        if (depth > 3 || !_nums.TryGetValue(numId, out var num))
            return null;
        int? absId = num.AbstractNumId?.Val?.Value;
        if (absId == null || !_abstracts.TryGetValue(absId.Value, out var abs))
            return null;

        // An abstract definition may just link to a numbering style.
        if (abs.NumberingStyleLink?.Val?.Value is { } link && !abs.Elements<Level>().Any())
        {
            var linkedNumId = _styles.Numbering(link)?.NumberingId?.Val?.Value
                ?? _styles.Numbering(_styles.FindIdByName(link))?.NumberingId?.Val?.Value;
            return linkedNumId is int lid ? Get(lid, ilvl, depth + 1) : null;
        }

        var ov = num.Elements<LevelOverride>().FirstOrDefault(o => o.LevelIndex?.Value == ilvl);
        var level = ov?.Level ?? abs.Elements<Level>().FirstOrDefault(l => l.LevelIndex?.Value == ilvl);

        var fmt = level?.NumberingFormat?.Val;
        bool bullet = level == null || fmt == null || fmt.Value == NumberFormatValues.Bullet || fmt.Value == NumberFormatValues.None;
        int start = ov?.StartOverrideNumberingValue?.Val?.Value ?? level?.StartNumberingValue?.Val?.Value ?? 1;
        int indent = WordUtil.IndentLeft(level?.PreviousParagraphProperties?.Indentation) ?? 720 * (ilvl + 1);
        return new LevelInfo(bullet, start, indent);
    }
}

internal static class WordUtil
{
    public static int? IndentLeft(Indentation? ind)
    {
        string? v = ind?.Left?.Value ?? ind?.Start?.Value;
        return v != null && int.TryParse(v, out int i) ? i : null;
    }

    public static bool? Toggle(OnOffType? e) => e == null ? null : e.Val == null || e.Val.Value;
}
