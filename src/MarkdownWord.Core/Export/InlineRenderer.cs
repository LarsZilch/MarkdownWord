using System.Text;
using System.Text.RegularExpressions;

using static MarkdownWord.Core.Compat;

namespace MarkdownWord.Core.Export;

internal enum InlineMode
{
    Paragraph,
    Heading,
    TableCell,
}

/// <summary>
/// Serializes inline atoms to CommonMark: emphasis nesting, minimal escaping and line wrapping.
/// </summary>
internal static partial class InlineRenderer
{
    // Placeholders inside the intermediate string: a space where the wrapper may break,
    // and a forced line end.
    private const char Soft = '\u0001';
    private const char Hard = '\u0002';

    private enum MarkerKind
    {
        Link,
        Strike,
        Bold,
        Italic,
    }

    private sealed record Marker(MarkerKind Kind, string? Url, string? Title, string Delimiter);

    public static List<string> Render(IReadOnlyList<Atom> input, int width, InlineMode mode, bool preserveHtml)
    {
        var atoms = Prepare(input, mode, preserveHtml);
        if (atoms.Count == 0)
            return new List<string>();
        string s = Emit(atoms, mode);
        var lines = Wrap(s, width, mode);
        if (mode == InlineMode.Heading && lines.Count > 0 && lines[^1].EndsWith('#') && !lines[^1].EndsWith("\\#"))
            lines[^1] = lines[^1][..^1] + "\\#";
        return lines;
    }

    // ---------------------------------------------------------------- preparation

    private static bool HasFormat(Atom a) => a.Bold || a.Italic || a.Strike || a.Url != null;

    private static bool Formattable(Atom? a) => a != null && a.Kind is AtomKind.Text or AtomKind.Code or AtomKind.Image;

    private static Atom Space(Atom a, Atom? other)
    {
        bool f = Formattable(other);
        return new Atom
        {
            Kind = AtomKind.Text,
            Text = " ",
            Bold = f && a.Bold && other!.Bold,
            Italic = f && a.Italic && other!.Italic,
            Strike = f && a.Strike && other!.Strike,
            Url = f && a.Url == other!.Url ? a.Url : null,
            Title = f && a.Url == other!.Url ? a.Title : null,
        };
    }

    private static List<Atom> Prepare(IReadOnlyList<Atom> input, InlineMode mode, bool preserveHtml)
    {
        var list = new List<Atom>();
        foreach (var a in input)
        {
            switch (a.Kind)
            {
                case AtomKind.Html when !preserveHtml:
                    continue;
                case AtomKind.Break when mode == InlineMode.Heading:
                    list.Add(new Atom { Kind = AtomKind.Text, Text = " " });
                    continue;
                case AtomKind.Text:
                {
                    string t = a.Text.Replace('\t', ' ').Replace('\n', ' ').Replace("\r", string.Empty)
                        .Replace(Soft.ToString(), string.Empty).Replace(Hard.ToString(), string.Empty);
                    t = MultiSpaceRegex().Replace(t, " ");
                    if (t.Length > 0)
                        list.Add(a.With(t));
                    continue;
                }
                case AtomKind.Code or AtomKind.Raw or AtomKind.Html when a.Text.Length == 0:
                    continue;
                default:
                    list.Add(a);
                    continue;
            }
        }

        // Move whitespace at the edges of formatted text outside the formatting:
        // "**bold **" is not valid emphasis.
        var split = new List<Atom>();
        for (int i = 0; i < list.Count; i++)
        {
            var a = list[i];
            if (a.Kind != AtomKind.Text || !HasFormat(a))
            {
                split.Add(a);
                continue;
            }
            var prev = i > 0 ? list[i - 1] : null;
            var next = i + 1 < list.Count ? list[i + 1] : null;
            string t = a.Text;
            string core = t.Trim(' ');
            if (core.Length == 0)
            {
                split.Add(Space(Space(a, prev), next));
                continue;
            }
            if (t[0] == ' ')
                split.Add(Space(a, prev));
            split.Add(a.With(core));
            if (t[^1] == ' ')
                split.Add(Space(a, next));
        }

        // Merge equal neighbours, collapse spaces across atom boundaries.
        var merged = new List<Atom>();
        foreach (var a in split)
        {
            if (a.Kind == AtomKind.Text && merged.Count > 0)
            {
                var last = merged[^1];
                if (last.Kind == AtomKind.Text && last.Text.EndsWith(' ') && a.Text.StartsWith(' '))
                {
                    var trimmed = a.Text.TrimStart(' ');
                    if (trimmed.Length == 0)
                        continue;
                    var b = a.With(trimmed);
                    if (last.SameFormat(b))
                        last.Text += b.Text;
                    else
                        merged.Add(b);
                    continue;
                }
                if (last.Kind == AtomKind.Text && last.SameFormat(a))
                {
                    last.Text += a.Text;
                    continue;
                }
            }
            merged.Add(a);
        }

        // Trim at paragraph edges and around hard breaks.
        for (int pass = 0; pass < 2; pass++)
        {
            for (int i = 0; i < merged.Count; i++)
            {
                var a = merged[i];
                if (a.Kind != AtomKind.Text)
                    continue;
                if (i == 0 || merged[i - 1].Kind == AtomKind.Break)
                    a.Text = a.Text.TrimStart(' ');
                if (i == merged.Count - 1 || merged[i + 1].Kind == AtomKind.Break)
                    a.Text = a.Text.TrimEnd(' ');
                if (a.Text.Length == 0)
                {
                    merged.RemoveAt(i);
                    i--;
                }
            }
            // Leading / trailing / doubled breaks carry no meaning.
            while (merged.Count > 0 && merged[0].Kind == AtomKind.Break)
                merged.RemoveAt(0);
            while (merged.Count > 0 && merged[^1].Kind == AtomKind.Break)
                merged.RemoveAt(merged.Count - 1);
        }
        return merged;
    }

    private static readonly Regex MultiSpaceRegexInstance = new(" {2,}", RegexOptions.Compiled);
    private static Regex MultiSpaceRegex() => MultiSpaceRegexInstance;

    // ---------------------------------------------------------------- emission

    private static bool IsNeutral(Atom a) => a.Kind is AtomKind.Break or AtomKind.FootnoteRef;

    private static bool Has(Atom a, MarkerKind kind, string? url, string? title) => kind switch
    {
        MarkerKind.Link => a.Url != null && a.Url == url && (a.Kind == AtomKind.Image || a.Title == title),
        MarkerKind.Strike => a.Strike,
        MarkerKind.Bold => a.Bold,
        MarkerKind.Italic => a.Italic,
        _ => false,
    };

    private static List<(MarkerKind Kind, string? Url, string? Title)> Desired(Atom a)
    {
        var d = new List<(MarkerKind, string?, string?)>();
        if (a.Kind is AtomKind.Raw or AtomKind.Html)
            return d;
        if (a.Url != null)
            d.Add((MarkerKind.Link, a.Url, a.Kind == AtomKind.Image ? null : a.Title));
        if (a.Strike)
            d.Add((MarkerKind.Strike, null, null));
        if (a.Bold)
            d.Add((MarkerKind.Bold, null, null));
        if (a.Italic)
            d.Add((MarkerKind.Italic, null, null));
        return d;
    }

    private static int RunLength(List<Atom> atoms, int from, MarkerKind kind, string? url, string? title)
    {
        int n = 0;
        for (int i = from; i < atoms.Count; i++)
        {
            if (IsNeutral(atoms[i]))
                continue;
            if (!Has(atoms[i], kind, url, title))
                break;
            n++;
        }
        return n;
    }

    private static string Emit(List<Atom> atoms, InlineMode mode)
    {
        var sb = new StringBuilder();
        var open = new List<Marker>();

        int i = 0;
        while (i < atoms.Count)
        {
            var a = atoms[i];
            if (a.Kind == AtomKind.Break)
            {
                sb.Append(mode == InlineMode.TableCell ? "<br>" : "\\" + Hard);
                i++;
                continue;
            }

            if (!IsNeutral(a))
            {
                var desired = Desired(a);

                // Close everything from the first marker that is no longer wanted.
                int keep = 0;
                while (keep < open.Count && desired.Any(d => d.Kind == open[keep].Kind && d.Url == open[keep].Url && d.Title == open[keep].Title))
                    keep++;
                bool closedStar = false;
                for (int j = open.Count - 1; j >= keep; j--)
                {
                    string close = Close(open[j]);
                    sb.Append(close);
                    closedStar = close.EndsWith('*');
                    open.RemoveAt(j);
                }

                var missing = desired
                    .Where(d => !open.Any(o => o.Kind == d.Kind && o.Url == d.Url && o.Title == d.Title))
                    .OrderByDescending(d => RunLength(atoms, i, d.Kind, d.Url, d.Title))
                    .ThenBy(d => d.Kind)
                    .ToList();

                bool skipped = false;
                foreach (var d in missing)
                {
                    if (d.Kind == MarkerKind.Link && TryAutolink(atoms, ref i, d.Url!, sb))
                    {
                        skipped = true;
                        break;
                    }
                    var m = new Marker(d.Kind, d.Url, d.Title, OpenDelimiter(d.Kind, closedStar));
                    sb.Append(m.Kind == MarkerKind.Link ? "[" : m.Delimiter);
                    closedStar = false;
                    open.Add(m);
                }
                if (skipped)
                    continue;
            }

            sb.Append(Content(atoms, i, mode, sb));
            i++;
        }

        for (int j = open.Count - 1; j >= 0; j--)
            sb.Append(Close(open[j]));
        return sb.ToString();
    }

    private static string OpenDelimiter(MarkerKind kind, bool afterStar)
    {
        // Right after a closing "*" run, switch to "_" so the runs do not fuse.
        return kind switch
        {
            MarkerKind.Bold => afterStar ? "__" : "**",
            MarkerKind.Italic => afterStar ? "_" : "*",
            MarkerKind.Strike => "~~",
            _ => string.Empty,
        };
    }

    private static string Close(Marker m) => m.Kind == MarkerKind.Link
        ? "](" + FormatUrl(m.Url!) + FormatTitle(m.Title) + ")"
        : m.Delimiter;

    /// <summary>Writes &lt;url&gt; when the link text is the URL itself.</summary>
    private static bool TryAutolink(List<Atom> atoms, ref int i, string url, StringBuilder sb)
    {
        var text = new StringBuilder();
        int j = i;
        while (j < atoms.Count && atoms[j].Url == url)
        {
            var a = atoms[j];
            if (a.Kind != AtomKind.Text || a.Bold || a.Italic || a.Strike || a.Title != null)
                return false;
            text.Append(a.Text);
            j++;
        }
        string t = text.ToString();
        bool match = (t == url && AutolinkSchemeRegex().IsMatch(url)) || ("mailto:" + t == url && t.Contains('@'));
        if (!match || t.Contains(' ') || t.Contains('<') || t.Contains('>'))
            return false;
        sb.Append('<').Append(t).Append('>');
        i = j;
        return true;
    }

    private static readonly Regex AutolinkSchemeRegexInstance = new(@"^[a-zA-Z][a-zA-Z0-9+.\-]{1,31}:[^\s<>]*$", RegexOptions.Compiled);
    private static Regex AutolinkSchemeRegex() => AutolinkSchemeRegexInstance;

    private static char NextChar(List<Atom> atoms, int i)
    {
        if (i + 1 >= atoms.Count)
            return '\n';
        var n = atoms[i + 1];
        if (n.Url != null && n.Url != atoms[i].Url)
            return '[';
        return n.Kind switch
        {
            AtomKind.Text => n.Text.Length > 0 ? n.Text[0] : ' ',
            AtomKind.Code => '`',
            AtomKind.Image => '!',
            AtomKind.FootnoteRef => '[',
            AtomKind.Break => '\\',
            AtomKind.Raw or AtomKind.Html => n.Text.Length > 0 ? n.Text[0] : ' ',
            _ => ' ',
        };
    }

    private static string Content(List<Atom> atoms, int i, InlineMode mode, StringBuilder sb)
    {
        var a = atoms[i];
        switch (a.Kind)
        {
            case AtomKind.Text:
            {
                bool lineStart = sb.Length == 0 || sb[^1] == Hard;
                char prev = sb.Length == 0 || sb[^1] == Hard ? ' ' : sb[^1];
                string escaped = EscapeText(a.Text, prev, NextChar(atoms, i), mode);
                return lineStart ? EscapeLineStart(escaped) : escaped;
            }
            case AtomKind.Code:
                return CodeSpan(a.Text, mode);
            case AtomKind.Image:
                return "![" + EscapeLabel(a.Text) + "](" + FormatUrl(a.Src ?? string.Empty) + FormatTitle(a.Title) + ")";
            case AtomKind.FootnoteRef:
                return "[^" + a.Footnote + "]";
            case AtomKind.Raw:
                return a.Text.Replace("\r\n", "\n").Replace('\n', Hard);
            case AtomKind.Html:
                return a.Text.Replace('\n', ' ');
            default:
                return string.Empty;
        }
    }

    private static bool IsWs(char c) => c is ' ' or '\n' or '\t' or Soft or Hard || char.IsWhiteSpace(c);

    private static bool IsAsciiPunct(char c) => c < 128 && char.IsPunctuation(c) || c is '$' or '+' or '<' or '=' or '>' or '^' or '`' or '|' or '~';

    private static readonly Regex EntityRegexInstance = new(@"\G&(#[0-9]{1,7}|#[xX][0-9a-fA-F]{1,6}|[a-zA-Z][a-zA-Z0-9]{1,31});", RegexOptions.Compiled);
    private static Regex EntityRegex() => EntityRegexInstance;

    internal static string EscapeText(string text, char before, char after, InlineMode mode)
    {
        var sb = new StringBuilder(text.Length + 8);
        for (int k = 0; k < text.Length; k++)
        {
            char c = text[k];
            char prev = k > 0 ? text[k - 1] : before;
            char next = k + 1 < text.Length ? text[k + 1] : after;
            switch (c)
            {
                case ' ':
                    sb.Append(mode == InlineMode.Paragraph ? Soft : ' ');
                    break;
                case '\\':
                    sb.Append(IsAsciiPunct(next) || next == '\n' ? "\\\\" : "\\");
                    break;
                case '*':
                    sb.Append(IsWs(prev) && IsWs(next) ? "*" : "\\*");
                    break;
                case '_':
                    sb.Append((char.IsLetterOrDigit(prev) && char.IsLetterOrDigit(next)) || (IsWs(prev) && IsWs(next)) ? "_" : "\\_");
                    break;
                case '`':
                    sb.Append("\\`");
                    break;
                case '[':
                    sb.Append(next == '^' ? "\\[" : "[");
                    break;
                case ']':
                    sb.Append(next is '(' or '[' or ':' ? "\\]" : "]");
                    break;
                case '<':
                    sb.Append(IsAsciiLetter(next) || next is '/' or '!' or '?' ? "\\<" : "<");
                    break;
                case '~':
                    sb.Append(prev == '~' || next == '~' ? "\\~" : "~");
                    break;
                case '&':
                    sb.Append(EntityRegex().IsMatch(text, k) ? "\\&" : "&");
                    break;
                case '|':
                    sb.Append(mode == InlineMode.TableCell ? "\\|" : "|");
                    break;
                case '!':
                    sb.Append(next == '[' ? "\\!" : "!");
                    break;
                default:
                    sb.Append(c);
                    break;
            }
        }
        return sb.ToString();
    }

    private static readonly Regex LineStartRegexInstance = new(@"^(#{1,6}(?=[\u0001 ]|$)|>|[-+*](?=[\u0001 ]|$)|=+(?=$)|-+(?=$)|`{3,}|~{3,})", RegexOptions.Compiled);
    private static Regex LineStartRegex() => LineStartRegexInstance;

    private static readonly Regex OrderedStartRegexInstance = new(@"^(\d{1,9})([.)])(?=[\u0001 ]|$)", RegexOptions.Compiled);
    private static Regex OrderedStartRegex() => OrderedStartRegexInstance;

    /// <summary>Escapes text at the start of a line that would otherwise begin a block.</summary>
    internal static string EscapeLineStart(string s)
    {
        if (LineStartRegex().IsMatch(s))
            return "\\" + s;
        var m = OrderedStartRegex().Match(s);
        if (m.Success)
            return m.Groups[1].Value + "\\" + s[m.Groups[1].Length..];
        return s;
    }

    private static string CodeSpan(string text, InlineMode mode)
    {
        string content = text.Replace('\n', ' ');
        if (mode == InlineMode.TableCell)
            content = content.Replace("|", "\\|");
        int longest = 0, run = 0;
        foreach (char c in content)
        {
            run = c == '`' ? run + 1 : 0;
            longest = Math.Max(longest, run);
        }
        string fence = new('`', longest + 1);
        bool pad = content.StartsWith('`') || content.EndsWith('`')
            || (content.StartsWith(' ') && content.EndsWith(' ') && content.Trim().Length > 0);
        return pad ? fence + " " + content + " " + fence : fence + content + fence;
    }

    private static string EscapeLabel(string text)
    {
        var sb = new StringBuilder();
        foreach (char c in text.Replace('\n', ' '))
        {
            if (c is '[' or ']' or '\\' or '*' or '_' or '`')
                sb.Append('\\');
            sb.Append(c);
        }
        return sb.ToString();
    }

    internal static string FormatUrl(string url)
    {
        if (url.Length == 0)
            return "<>";
        int depth = 0;
        bool balanced = true;
        foreach (char c in url)
        {
            if (c == '(')
                depth++;
            else if (c == ')' && --depth < 0)
                balanced = false;
        }
        if (!balanced || depth != 0 || url.Any(c => c is ' ' or '<' or '>' || char.IsControl(c)))
            return "<" + url.Replace("<", "%3C").Replace(">", "%3E") + ">";
        return url;
    }

    private static string FormatTitle(string? title) =>
        title == null || title.Length == 0 ? string.Empty : " \"" + title.Replace('\n', ' ').Replace("\\", "\\\\").Replace("\"", "\\\"") + "\"";

    // ---------------------------------------------------------------- wrapping

    private static readonly Regex RiskyLineStartRegexInstance = new(@"^(#{1,6}|[-+*]|\d{1,9}[.)]|=+|-+|>.*|`{3,}.*|~{3,}.*|\|.*|<.*)$", RegexOptions.Compiled);
    private static Regex RiskyLineStartRegex() => RiskyLineStartRegexInstance;

    private static List<string> Wrap(string s, int width, InlineMode mode)
    {
        var lines = new List<string>();
        foreach (var segment in s.Split(Hard))
        {
            var words = segment.Split(Soft);
            if (mode != InlineMode.Paragraph || width == int.MaxValue)
            {
                lines.Add(string.Join(" ", words));
                continue;
            }

            var line = new StringBuilder(words[0]);
            for (int k = 1; k < words.Length; k++)
            {
                string w = words[k];
                // Never start a line with something that would begin a new block.
                if (line.Length > 0 && w.Length > 0 && line.Length + 1 + w.Length > width && !RiskyLineStartRegex().IsMatch(w))
                {
                    lines.Add(line.ToString());
                    line.Clear().Append(w);
                }
                else
                {
                    line.Append(' ').Append(w);
                }
            }
            lines.Add(line.ToString());
        }
        return lines;
    }
}
