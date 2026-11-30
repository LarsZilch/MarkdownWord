namespace MarkdownWord.Core.Export;

/// <summary>Serializes the block model to CommonMark/GFM text according to the settings.</summary>
internal sealed class MarkdownWriter
{
    private const int MinWidth = 20;
    private readonly ConversionSettings _s;

    public MarkdownWriter(ConversionSettings settings)
    {
        _s = settings;
    }

    private int RootWidth => _s.KeepParagraphOnSingleLine ? int.MaxValue : Math.Max(MinWidth, _s.WrapColumn);

    private static int Narrow(int width, int by) => width == int.MaxValue ? width : Math.Max(MinWidth, width - by);

    public string Write(MdDocument doc)
    {
        var lines = new List<string>();
        if (doc.FrontMatter.Count > 0)
        {
            lines.Add("---");
            lines.AddRange(doc.FrontMatter);
            lines.Add("---");
        }

        var body = RenderBlocks(doc.Blocks, RootWidth, tight: false);
        if (body.Count > 0)
        {
            if (lines.Count > 0)
                lines.Add(string.Empty);
            lines.AddRange(body);
        }

        for (int i = 0; i < doc.Footnotes.Count; i++)
        {
            var note = RenderBlocks(doc.Footnotes[i], Narrow(RootWidth, 4), tight: false);
            if (lines.Count > 0)
                lines.Add(string.Empty);
            string label = $"[^{i + 1}]:";
            if (note.Count == 0)
            {
                lines.Add(label);
                continue;
            }
            lines.Add(label + " " + note[0]);
            lines.AddRange(note.Skip(1).Select(l => l.Length == 0 ? l : "    " + l));
        }

        return lines.Count == 0 ? string.Empty : string.Join("\n", lines) + "\n";
    }

    private List<string> RenderBlocks(List<MdBlock> blocks, int width, bool tight)
    {
        var result = new List<string>();
        MdBlock? prev = null;
        bool prevListAlternate = false;

        foreach (var block in blocks)
        {
            bool alternate = false;
            List<string> lines;
            switch (block)
            {
                case MdList list:
                    // Two adjacent lists of the same kind would merge; switch the marker.
                    alternate = prev is MdList pl && pl.Ordered == list.Ordered && !prevListAlternate;
                    lines = RenderList(list, width, alternate);
                    break;
                default:
                    lines = RenderBlock(block, width);
                    break;
            }
            if (lines.Count == 0)
                continue;

            if (result.Count > 0)
            {
                bool glue = tight && prev is MdParagraph && block is MdList l && (!l.Ordered || l.Start == 1);
                if (!glue)
                    result.Add(string.Empty);
            }
            result.AddRange(lines);
            prev = block;
            prevListAlternate = alternate;
        }
        return result;
    }

    private List<string> RenderBlock(MdBlock block, int width) => block switch
    {
        MdParagraph p => InlineRenderer.Render(p.Inlines, width, InlineMode.Paragraph, _s.PreserveHtml),
        MdHeading h => RenderHeading(h),
        MdCode c => RenderCode(c),
        MdQuote q => RenderQuote(q, width),
        MdTable t => RenderTable(t),
        MdRule => new List<string> { "---" },
        MdHtml html => _s.PreserveHtml ? new List<string>(html.Lines) : new List<string>(),
        _ => new List<string>(),
    };

    private List<string> RenderHeading(MdHeading h)
    {
        string marks = new('#', Compat.Clamp(h.Level, 1, 6));
        var text = InlineRenderer.Render(h.Inlines, int.MaxValue, InlineMode.Heading, _s.PreserveHtml);
        return new List<string> { text.Count == 0 ? marks : marks + " " + string.Join(" ", text) };
    }

    private List<string> RenderCode(MdCode code)
    {
        var body = new List<string>(code.Lines);
        while (body.Count > 0 && string.IsNullOrWhiteSpace(body[^1]))
            body.RemoveAt(body.Count - 1);

        char ch = _s.CodeFence == CodeFenceStyle.Tildes ? '~' : '`';
        int longest = 0;
        foreach (var line in body)
        {
            string t = line.TrimStart();
            int run = 0;
            while (run < t.Length && t[run] == ch)
                run++;
            longest = Math.Max(longest, run);
        }
        string fence = new(ch, Math.Max(3, longest + 1));
        string info = code.Language?.Trim() ?? string.Empty;
        if (ch == '`')
            info = info.Replace("`", string.Empty);

        var lines = new List<string> { fence + info };
        lines.AddRange(body);
        lines.Add(fence);
        return lines;
    }

    private List<string> RenderQuote(MdQuote quote, int width)
    {
        var inner = RenderBlocks(quote.Blocks, Narrow(width, 2), tight: false);
        return inner.Select(l => l.Length == 0 ? ">" : "> " + l).ToList();
    }

    private List<string> RenderList(MdList list, int width, bool alternate)
    {
        var result = new List<string>();
        int number = list.Start;
        bool tight = _s.NoEmptyLinesBetweenListItems;
        int baseIndent = _s.CompactIndent ? 2 : 4;
        bool first = true;

        foreach (var item in list.Items)
        {
            string marker = list.Ordered
                ? number++ + (alternate ? ")" : ".")
                : alternate ? "*" : "-";
            int indent = Math.Max(baseIndent, marker.Length + 1);
            var body = RenderBlocks(item.Blocks, Narrow(width, indent), tight);
            if (body.Count == 0)
                continue;

            if (!first && !tight)
                result.Add(string.Empty);
            first = false;

            result.Add(marker + " " + body[0]);
            string pad = new(' ', indent);
            result.AddRange(body.Skip(1).Select(l => l.Length == 0 ? l : pad + l));
        }
        return result;
    }

    private List<string> RenderTable(MdTable table)
    {
        if (table.Rows.Count == 0)
            return new List<string>();

        var rows = table.Rows
            .Select(r => r.Select(c => string.Join(" ", InlineRenderer.Render(c, int.MaxValue, InlineMode.TableCell, _s.PreserveHtml))).ToList())
            .ToList();
        int cols = Math.Max(1, rows.Max(r => r.Count));
        foreach (var r in rows)
        {
            while (r.Count < cols)
                r.Add(string.Empty);
        }

        var widths = new int[cols];
        for (int c = 0; c < cols; c++)
            widths[c] = Math.Max(3, rows.Max(r => r[c].Length));

        string Row(List<string> cells) =>
            "| " + string.Join(" | ", cells.Select((cell, c) => cell.PadRight(widths[c]))) + " |";

        var lines = new List<string> { Row(rows[0]) };
        var delims = new List<string>();
        for (int c = 0; c < cols; c++)
        {
            var align = c < table.Aligns.Count ? table.Aligns[c] : MdAlign.None;
            int w = widths[c];
            delims.Add(align switch
            {
                MdAlign.Left => ":" + new string('-', w - 1),
                MdAlign.Center => ":" + new string('-', w - 2) + ":",
                MdAlign.Right => new string('-', w - 1) + ":",
                _ => new string('-', w),
            });
        }
        lines.Add("| " + string.Join(" | ", delims) + " |");
        lines.AddRange(rows.Skip(1).Select(Row));
        return lines;
    }
}
