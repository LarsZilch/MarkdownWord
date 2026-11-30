using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using MarkdownWord.Core.Docx;
using A = DocumentFormat.OpenXml.Drawing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using V = DocumentFormat.OpenXml.Vml;

using static MarkdownWord.Core.Compat;

namespace MarkdownWord.Core.Export;

/// <summary>Reads a WordprocessingML package into the intermediate Markdown model.</summary>
internal sealed partial class DocxReader
{
    private static readonly HashSet<string> MonoFonts = new(StringComparer.OrdinalIgnoreCase)
    {
        "Consolas", "Courier New", "Courier", "Cascadia Code", "Cascadia Mono", "Lucida Console",
        "Lucida Sans Typewriter", "Menlo", "Monaco", "Source Code Pro", "Fira Code", "Fira Mono",
        "JetBrains Mono", "DejaVu Sans Mono", "Liberation Mono", "Roboto Mono", "Ubuntu Mono", "Inconsolata",
    };

    private static readonly HashSet<string> ImageExtensions = new(StringComparer.OrdinalIgnoreCase)
    {
        ".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".svg", ".emf", ".wmf", ".webp",
    };

    private readonly MainDocumentPart _main;
    private readonly StyleSheet _styles;
    private readonly NumberingInfo _numbering;
    private readonly ConversionSettings _settings;

    private readonly Dictionary<string, string> _mediaByHash = new();
    private readonly HashSet<string> _usedMediaPaths = new(StringComparer.OrdinalIgnoreCase);
    private int _imageCounter;
    private readonly Dictionary<(int NumId, int Level), int> _listCounters = new();

    public MdDocument Document { get; } = new();
    public List<MediaFile> Media { get; } = new();

    public DocxReader(WordprocessingDocument doc, ConversionSettings settings)
    {
        _main = doc.MainDocumentPart ?? throw new InvalidDataException("The document has no main part.");
        _styles = new StyleSheet(_main);
        _numbering = new NumberingInfo(_main, _styles);
        _settings = settings;
    }

    public MdDocument Read()
    {
        var body = _main.Document?.Body;
        if (body != null)
            Document.Blocks.AddRange(ReadBlocks(body.ChildElements, _main));
        return Document;
    }

    // ---------------------------------------------------------------- blocks

    private readonly record struct Item(OpenXmlElement Element, string? CodeLanguage, object? Group);

    private List<MdBlock> ReadBlocks(IEnumerable<OpenXmlElement> elements, OpenXmlPart part)
    {
        var asm = new Assembler(this, part);
        foreach (var item in Flatten(elements, null, null))
            asm.Add(item);
        return asm.Root;
    }

    private static IEnumerable<Item> Flatten(IEnumerable<OpenXmlElement> elements, string? lang, object? group)
    {
        foreach (var e in elements)
        {
            switch (e)
            {
                case Paragraph:
                case Table:
                    yield return new Item(e, lang, group);
                    break;

                case SdtBlock sdt:
                {
                    string? tag = sdt.SdtProperties?.GetFirstChild<Tag>()?.Val?.Value;
                    string? innerLang = lang;
                    object? innerGroup = group;
                    if (tag != null && tag.StartsWith(StyleNames.CodeLanguageTagPrefix, StringComparison.Ordinal))
                    {
                        innerLang = tag[StyleNames.CodeLanguageTagPrefix.Length..];
                        innerGroup = sdt;
                    }
                    if (sdt.SdtContentBlock != null)
                    {
                        foreach (var i in Flatten(sdt.SdtContentBlock.ChildElements, innerLang, innerGroup))
                            yield return i;
                    }
                    break;
                }

                case CustomXmlBlock cx:
                    foreach (var i in Flatten(cx.ChildElements, lang, group))
                        yield return i;
                    break;
            }
        }
    }

    private bool IsCodeStyle(string? styleId) =>
        _styles.Is(styleId, StyleNames.CodeBlock, "Source Code", "HTML Preformatted", "Code", "Plain Text");

    private bool IsQuoteStyle(string? styleId) =>
        _styles.Is(styleId, StyleNames.BlockQuote, "Quote", "Intense Quote", "Block Text");

    private int? HeadingLevel(Paragraph p, string? styleId)
    {
        if (_styles.Is(styleId, "Title"))
            return 1;
        int? lvl = p.ParagraphProperties?.OutlineLevel?.Val?.Value ?? _styles.OutlineLevel(styleId);
        if (lvl is >= 0 and <= 8)
            return Math.Min(lvl.Value + 1, 6);
        foreach (var s in _styles.Chain(styleId))
        {
            var m = HeadingNameRegex().Match(s.StyleName?.Val?.Value ?? string.Empty);
            if (m.Success)
                return Math.Min(int.Parse(m.Groups[1].Value), 6);
        }
        return null;
    }

    private static readonly Regex HeadingNameRegexInstance = new(@"^heading (\d)$", RegexOptions.IgnoreCase | RegexOptions.Compiled);
    private static Regex HeadingNameRegex() => HeadingNameRegexInstance;

    /// <summary>A paragraph whose text is entirely in a monospace font (direct formatting) is treated as code.</summary>
    private bool IsMonospaceParagraph(Paragraph p)
    {
        bool any = false;
        foreach (var run in p.Descendants<Run>())
        {
            if (!run.Elements<Text>().Any(t => !string.IsNullOrWhiteSpace(t.Text)))
                continue;
            if (!IsMonoFont(run.RunProperties?.RunFonts))
                return false;
            any = true;
        }
        return any;
    }

    private static bool IsMonoFont(RunFonts? f) =>
        f != null && (f.Ascii?.Value ?? f.HighAnsi?.Value) is { } name && MonoFonts.Contains(name);

    private static bool HasBottomBorder(ParagraphProperties? pPr) =>
        pPr?.ParagraphBorders?.BottomBorder?.Val is { } v && v.Value != BorderValues.None && v.Value != BorderValues.Nil;

    private static string PlainText(Paragraph p)
    {
        var sb = new StringBuilder();
        foreach (var e in p.Descendants())
        {
            switch (e)
            {
                case Text t: sb.Append(t.Text); break;
                case TabChar: sb.Append('\t'); break;
                case Break b when b.Type == null || b.Type.Value == BreakValues.TextWrapping: sb.Append('\n'); break;
                case CarriageReturn: sb.Append('\n'); break;
                case NoBreakHyphen: sb.Append('-'); break;
            }
        }
        return sb.ToString();
    }

    private sealed class ListFrame
    {
        public required MdList List;
        public required int Level;
        public required int NumId;
        public required int Indent;
        public required MdListItem Item;
    }

    /// <summary>Turns the flat paragraph sequence into nested Markdown blocks.</summary>
    private sealed class Assembler
    {
        private readonly DocxReader _r;
        private readonly OpenXmlPart _part;
        private readonly List<ListFrame> _lists = new();
        private readonly List<MdQuote> _quotes = new();
        private MdCode? _code;
        private object? _codeGroup;
        private List<MdBlock>? _codeTarget;
        private MdHtml? _html;

        public List<MdBlock> Root { get; } = new();

        public Assembler(DocxReader reader, OpenXmlPart part)
        {
            _r = reader;
            _part = part;
        }

        public void Add(Item item)
        {
            if (item.Element is Table table)
            {
                CloseAll();
                Root.Add(_r.ReadTable(table, _part));
                return;
            }

            var p = (Paragraph)item.Element;
            var pPr = p.ParagraphProperties;
            string? styleId = _r._styles.ParagraphStyleId(p);

            if (_r._styles.Is(styleId, StyleNames.Metadata))
            {
                _r.Document.FrontMatter.Add(PlainText(p));
                return;
            }

            int styleIndent = _r._styles.IndentLeft(styleId) ?? 0;
            int indent = WordUtil.IndentLeft(pPr?.Indentation) ?? styleIndent;

            if (item.CodeLanguage != null || _r.IsCodeStyle(styleId) || (_lists.Count == 0 && _r.IsMonospaceParagraph(p)))
            {
                AddCode(p, item, indent);
                return;
            }
            _code = null;

            if (_r._styles.Is(styleId, StyleNames.HtmlBlock))
            {
                _lists.Clear();
                _quotes.Clear();
                if (_html == null)
                {
                    _html = new MdHtml();
                    Root.Add(_html);
                }
                _html.Lines.Add(PlainText(p));
                return;
            }
            _html = null;

            if (_r.HeadingLevel(p, styleId) is int level)
            {
                CloseAll();
                var h = new MdHeading { Level = level };
                foreach (var a in _r.ReadInlines(p, _part))
                {
                    a.Bold = false;
                    h.Inlines.Add(a);
                }
                Root.Add(h);
                return;
            }

            var atoms = _r.ReadInlines(p, _part);
            bool empty = atoms.All(a => a.Kind == AtomKind.Break || (a.Kind == AtomKind.Text && string.IsNullOrWhiteSpace(a.Text)));

            if (_r._styles.Is(styleId, StyleNames.HorizontalLine) || (empty && HasBottomBorder(pPr)))
            {
                CloseAll();
                Root.Add(new MdRule());
                return;
            }

            var numPr = pPr?.NumberingProperties;
            var styleNumPr = _r._styles.Numbering(styleId);
            int numId = numPr?.NumberingId?.Val?.Value ?? styleNumPr?.NumberingId?.Val?.Value ?? 0;
            int ilvl = numPr?.NumberingLevelReference?.Val?.Value ?? styleNumPr?.NumberingLevelReference?.Val?.Value ?? 0;
            if (numId > 0 && _r._numbering.Get(numId, ilvl) is LevelInfo info)
            {
                _quotes.Clear();
                MdParagraph? para = null;
                if (!empty)
                {
                    para = new MdParagraph();
                    para.Inlines.AddRange(atoms);
                }
                AddListItem(numId, ilvl, info, para);
                return;
            }

            if (empty)
            {
                // Empty paragraphs separate quotes but do not end lists.
                _quotes.Clear();
                return;
            }

            var mdp = new MdParagraph();
            mdp.Inlines.AddRange(atoms);

            if (_r.IsQuoteStyle(styleId))
            {
                _lists.Clear();
                int depth = 1 + Math.Max(0, (int)Math.Round((indent - styleIndent) / 720.0));
                AddQuote(mdp, depth);
                return;
            }
            _quotes.Clear();

            var target = ListTarget(indent);
            if (target != null)
            {
                target.Add(mdp);
            }
            else
            {
                _lists.Clear();
                Root.Add(mdp);
            }
        }

        private void CloseAll()
        {
            _lists.Clear();
            _quotes.Clear();
            _code = null;
            _html = null;
        }

        /// <summary>Finds the list item an indented paragraph continues, if any.</summary>
        private List<MdBlock>? ListTarget(int indent)
        {
            for (int i = _lists.Count - 1; i >= 0; i--)
            {
                if (indent >= _lists[i].Indent - 180)
                {
                    _lists.RemoveRange(i + 1, _lists.Count - i - 1);
                    return _lists[i].Item.Blocks;
                }
            }
            return null;
        }

        private void AddCode(Paragraph p, Item item, int indent)
        {
            _quotes.Clear();
            _html = null;
            var target = _lists.Count > 0 ? ListTarget(indent) : null;
            if (target == null)
            {
                _lists.Clear();
                target = Root;
            }

            string text = PlainText(p);
            var images = _r.ReadImages(p, _part);
            if (images.Count == 0 || text.Length > 0)
            {
                if (_code == null || _codeTarget != target || !Equals(_codeGroup, item.Group))
                {
                    _code = new MdCode { Language = item.CodeLanguage };
                    _codeGroup = item.Group;
                    _codeTarget = target;
                    target.Add(_code);
                }
                _code.Lines.AddRange(text.Split('\n'));
            }

            // Fenced code cannot contain images: they follow the block, which stays in one piece.
            if (images.Count > 0)
            {
                var para = new MdParagraph();
                para.Inlines.AddRange(images);
                target.Add(para);
            }
        }

        private void AddQuote(MdParagraph p, int depth)
        {
            _code = null;
            _html = null;
            while (_quotes.Count > depth)
                _quotes.RemoveAt(_quotes.Count - 1);
            while (_quotes.Count < depth)
            {
                var q = new MdQuote();
                (_quotes.Count == 0 ? Root : _quotes[^1].Blocks).Add(q);
                _quotes.Add(q);
            }
            _quotes[^1].Blocks.Add(p);
        }

        private void AddListItem(int numId, int ilvl, LevelInfo info, MdParagraph? para)
        {
            _code = null;
            _html = null;

            while (_lists.Count > 0 && _lists[^1].Level > ilvl)
                _lists.RemoveAt(_lists.Count - 1);

            // Word restarts deeper levels whenever a higher level item appears.
            foreach (var key in _r._listCounters.Keys.Where(k => k.NumId == numId && k.Level > ilvl).ToList())
                _r._listCounters.Remove(key);
            int count = _r._listCounters.GetValueOrDefault((numId, ilvl));
            _r._listCounters[(numId, ilvl)] = count + 1;

            var item = new MdListItem();
            if (para != null)
                item.Blocks.Add(para);

            if (_lists.Count > 0 && _lists[^1].Level == ilvl)
            {
                var top = _lists[^1];
                if (top.NumId == numId && top.List.Ordered == !info.Bullet)
                {
                    top.List.Items.Add(item);
                    top.Item = item;
                    return;
                }
                _lists.RemoveAt(_lists.Count - 1);
            }

            var list = new MdList { Ordered = !info.Bullet, Start = info.Start + count };
            list.Items.Add(item);
            (_lists.Count > 0 ? _lists[^1].Item.Blocks : Root).Add(list);
            _lists.Add(new ListFrame { List = list, Level = ilvl, NumId = numId, Indent = info.IndentLeft, Item = item });
        }
    }

    // ---------------------------------------------------------------- tables

    private MdTable ReadTable(Table table, OpenXmlPart part)
    {
        var md = new MdTable();
        bool firstRow = true;
        foreach (var row in table.Elements<TableRow>())
        {
            var cells = new List<List<Atom>>();
            foreach (var tc in row.Elements<TableCell>())
            {
                var tcPr = tc.TableCellProperties;
                var vMerge = tcPr?.VerticalMerge;
                bool continued = vMerge != null && (vMerge.Val == null || vMerge.Val.Value == MergedCellValues.Continue);

                var atoms = new List<Atom>();
                if (!continued)
                {
                    foreach (var p in tc.Descendants<Paragraph>())
                    {
                        var inl = ReadInlines(p, part);
                        if (inl.All(a => a.Kind == AtomKind.Text && string.IsNullOrWhiteSpace(a.Text)))
                            continue;
                        if (atoms.Count > 0)
                            atoms.Add(new Atom { Kind = AtomKind.Break });
                        atoms.AddRange(inl);
                    }
                }

                int span = tcPr?.GridSpan?.Val?.Value ?? 1;
                cells.Add(atoms);
                if (firstRow)
                    md.Aligns.Add(AlignOf(tc));
                for (int k = 1; k < span; k++)
                {
                    cells.Add(new List<Atom>());
                    if (firstRow)
                        md.Aligns.Add(MdAlign.None);
                }
            }
            md.Rows.Add(cells);
            firstRow = false;
        }

        int cols = md.Rows.Count == 0 ? 0 : md.Rows.Max(r => r.Count);
        foreach (var r in md.Rows)
        {
            while (r.Count < cols)
                r.Add(new List<Atom>());
        }
        while (md.Aligns.Count < cols)
            md.Aligns.Add(MdAlign.None);
        return md;
    }

    private static MdAlign AlignOf(TableCell tc)
    {
        var jc = tc.Elements<Paragraph>().FirstOrDefault()?.ParagraphProperties?.Justification?.Val;
        if (jc == null)
            return MdAlign.None;
        var v = jc.Value;
        if (v == JustificationValues.Center)
            return MdAlign.Center;
        if (v == JustificationValues.Right || v == JustificationValues.End)
            return MdAlign.Right;
        if (v == JustificationValues.Left || v == JustificationValues.Start)
            return MdAlign.Left;
        return MdAlign.None;
    }

    // ---------------------------------------------------------------- inlines

    private sealed class FieldState
    {
        public StringBuilder Instruction { get; } = new();
        public bool InResult { get; set; }
        public string? Url { get; set; }
    }

    private sealed class InlineState
    {
        public required OpenXmlPart Part { get; init; }
        public bool ParagraphBold { get; init; }
        public bool ParagraphItalic { get; init; }
        public List<Atom> Atoms { get; } = new();
        public List<FieldState> Fields { get; } = new();
        public List<(string Url, string? Title)> Links { get; } = new();

        public (string? Url, string? Title) CurrentLink()
        {
            for (int i = Fields.Count - 1; i >= 0; i--)
            {
                if (Fields[i].InResult && Fields[i].Url != null)
                    return (Fields[i].Url, null);
            }
            return Links.Count > 0 ? Links[^1] : (null, null);
        }

        public bool InInstruction => Fields.Any(f => !f.InResult);
    }

    private List<Atom> ReadInlines(Paragraph p, OpenXmlPart part)
    {
        string? styleId = _styles.ParagraphStyleId(p);
        var st = new InlineState
        {
            Part = part,
            ParagraphBold = WordUtil.Toggle(_styles.RunProperty<Bold>(styleId)) ?? false,
            ParagraphItalic = WordUtil.Toggle(_styles.RunProperty<Italic>(styleId)) ?? false,
        };
        Walk(p.ChildElements, st);
        return Merge(st.Atoms);
    }

    private void Walk(IEnumerable<OpenXmlElement> elements, InlineState st)
    {
        foreach (var e in elements)
        {
            switch (e)
            {
                case ParagraphProperties:
                    break;

                case Run run:
                    ReadRun(run, st);
                    break;

                case Hyperlink hl:
                {
                    string? url = null;
                    if (hl.Id?.Value is { } rid)
                        url = st.Part.HyperlinkRelationships.FirstOrDefault(r => r.Id == rid)?.Uri.OriginalString;
                    if (hl.Anchor?.Value is { } anchor)
                        url = (url ?? string.Empty) + "#" + anchor;
                    if (url != null)
                        st.Links.Add((url, hl.Tooltip?.Value));
                    Walk(hl.ChildElements, st);
                    if (url != null)
                        st.Links.RemoveAt(st.Links.Count - 1);
                    break;
                }

                case SimpleField fld:
                {
                    string? url = ParseHyperlinkField(fld.Instruction?.Value ?? string.Empty);
                    if (url != null)
                        st.Links.Add((url, null));
                    Walk(fld.ChildElements, st);
                    if (url != null)
                        st.Links.RemoveAt(st.Links.Count - 1);
                    break;
                }

                case DeletedRun:
                case MoveFromRun:
                    break;

                case SdtRun sdt:
                    if (sdt.SdtContentRun != null)
                        Walk(sdt.SdtContentRun.ChildElements, st);
                    break;

                case InsertedRun:
                case MoveToRun:
                case CustomXmlRun:
                    Walk(e.ChildElements, st);
                    break;

                default:
                    if (e.LocalName is "oMath" or "oMathPara")
                        Emit(st, AtomKind.Text, e.InnerText, false, false, false);
                    else if (e.LocalName is "dir" or "bdo" or "smartTag")
                        Walk(e.ChildElements, st);
                    break;
            }
        }
    }

    private void ReadRun(Run run, InlineState st)
    {
        var rPr = run.RunProperties;
        string? cs = rPr?.RunStyle?.Val?.Value;

        bool hidden = WordUtil.Toggle(rPr?.Vanish) ?? WordUtil.Toggle(_styles.RunProperty<Vanish>(cs)) ?? false;
        // In a bold/italic paragraph style, emphasis is what is explicitly switched off.
        bool? runBold = WordUtil.Toggle(rPr?.Bold) ?? WordUtil.Toggle(_styles.RunProperty<Bold>(cs));
        bool? runItalic = WordUtil.Toggle(rPr?.Italic) ?? WordUtil.Toggle(_styles.RunProperty<Italic>(cs));
        bool bold = st.ParagraphBold ? runBold == false : runBold ?? false;
        bool italic = st.ParagraphItalic ? runItalic == false : runItalic ?? false;
        bool strike = (WordUtil.Toggle(rPr?.Strike) ?? WordUtil.Toggle(_styles.RunProperty<Strike>(cs)) ?? false)
            || (WordUtil.Toggle(rPr?.DoubleStrike) ?? WordUtil.Toggle(_styles.RunProperty<DoubleStrike>(cs)) ?? false);

        AtomKind kind;
        if (_styles.Is(cs, StyleNames.RawMarkdown))
            kind = AtomKind.Raw;
        else if (_styles.Is(cs, StyleNames.HtmlInline))
            kind = AtomKind.Html;
        else if (_styles.Is(cs, StyleNames.InlineCode, "HTML Code", "Verbatim Char", "Source Code", "HTML Typewriter")
                 || IsMonoFont(rPr?.RunFonts) || IsMonoFont(_styles.RunProperty<RunFonts>(cs)))
            kind = AtomKind.Code;
        else
            kind = AtomKind.Text;

        foreach (var child in run.ChildElements)
        {
            switch (child)
            {
                case FieldChar fc:
                {
                    var type = fc.FieldCharType?.Value;
                    if (type == FieldCharValues.Begin)
                    {
                        st.Fields.Add(new FieldState());
                    }
                    else if (type == FieldCharValues.Separate && st.Fields.Count > 0)
                    {
                        var f = st.Fields[^1];
                        f.InResult = true;
                        f.Url = ParseHyperlinkField(f.Instruction.ToString());
                    }
                    else if (type == FieldCharValues.End && st.Fields.Count > 0)
                    {
                        st.Fields.RemoveAt(st.Fields.Count - 1);
                    }
                    continue;
                }
                case FieldCode code:
                    if (st.Fields.Count > 0 && !st.Fields[^1].InResult)
                        st.Fields[^1].Instruction.Append(code.Text);
                    continue;
            }

            if (st.InInstruction || hidden)
                continue;

            switch (child)
            {
                case Text t:
                    Emit(st, kind, t.Text, bold, italic, strike);
                    break;
                case TabChar:
                case PositionalTab:
                    Emit(st, kind, "\t", bold, italic, strike);
                    break;
                case Break br:
                    if (br.Type != null && br.Type.Value != BreakValues.TextWrapping)
                        break;
                    if (kind == AtomKind.Raw)
                        Emit(st, kind, "\n", false, false, false);
                    else
                        st.Atoms.Add(new Atom { Kind = AtomKind.Break });
                    break;
                case CarriageReturn:
                    st.Atoms.Add(new Atom { Kind = AtomKind.Break });
                    break;
                case NoBreakHyphen:
                    Emit(st, kind, "-", bold, italic, strike);
                    break;
                case Drawing drawing:
                    ReadDrawing(drawing, st, bold, italic, strike);
                    break;
                case Picture pict:
                    ReadVmlPicture(pict, st);
                    break;
                case FootnoteReference fr when fr.Id?.Value is long fid:
                    st.Atoms.Add(ReadNote(fid, endnote: false));
                    break;
                case EndnoteReference er when er.Id?.Value is long eid:
                    st.Atoms.Add(ReadNote(eid, endnote: true));
                    break;
            }
        }
    }

    private static void Emit(InlineState st, AtomKind kind, string text, bool bold, bool italic, bool strike)
    {
        if (text.Length == 0)
            return;
        var (url, title) = st.CurrentLink();
        bool plain = kind is AtomKind.Raw or AtomKind.Html;
        st.Atoms.Add(new Atom
        {
            Kind = kind,
            Text = text,
            Bold = !plain && bold,
            Italic = !plain && italic,
            Strike = !plain && strike,
            Url = plain ? null : url,
            Title = plain ? null : title,
        });
    }

    private static List<Atom> Merge(List<Atom> atoms)
    {
        var result = new List<Atom>();
        foreach (var a in atoms)
        {
            if (result.Count > 0)
            {
                var last = result[^1];
                if (last.Kind == a.Kind && a.Kind is AtomKind.Text or AtomKind.Code or AtomKind.Raw or AtomKind.Html && last.SameFormat(a))
                {
                    last.Text += a.Text;
                    continue;
                }
            }
            result.Add(a);
        }
        return result;
    }

    private static readonly Regex HyperlinkFieldRegexInstance = new(@"^\s*HYPERLINK\b(?<rest>.*)$", RegexOptions.IgnoreCase | RegexOptions.Singleline | RegexOptions.Compiled);
    private static Regex HyperlinkFieldRegex() => HyperlinkFieldRegexInstance;

    private static readonly Regex FieldTokenRegexInstance = new(@"\\(?<sw>[a-zA-Z])(\s+(""(?<q>[^""]*)""|(?<w>[^\s\\""]+)))?|""(?<arg>[^""]*)""|(?<word>[^\s\\""]+)", RegexOptions.Compiled);
    private static Regex FieldTokenRegex() => FieldTokenRegexInstance;

    internal static string? ParseHyperlinkField(string instruction)
    {
        var m = HyperlinkFieldRegex().Match(instruction);
        if (!m.Success)
            return null;
        string? url = null, anchor = null;
        foreach (Match t in FieldTokenRegex().Matches(m.Groups["rest"].Value))
        {
            if (t.Groups["sw"].Success)
            {
                if (t.Groups["sw"].Value == "l")
                    anchor = t.Groups["q"].Success ? t.Groups["q"].Value : t.Groups["w"].Value;
            }
            else if (url == null)
            {
                url = t.Groups["arg"].Success ? t.Groups["arg"].Value : t.Groups["word"].Value;
            }
        }
        if (url == null && anchor == null)
            return null;
        return anchor == null ? url : (url ?? string.Empty) + "#" + anchor;
    }

    // ---------------------------------------------------------------- notes

    private Atom ReadNote(long id, bool endnote)
    {
        IEnumerable<OpenXmlElement>? content;
        OpenXmlPart? part;
        if (endnote)
        {
            part = _main.EndnotesPart;
            content = _main.EndnotesPart?.Endnotes?.Elements<Endnote>().FirstOrDefault(n => n.Id?.Value == id)?.ChildElements;
        }
        else
        {
            part = _main.FootnotesPart;
            content = _main.FootnotesPart?.Footnotes?.Elements<Footnote>().FirstOrDefault(n => n.Id?.Value == id)?.ChildElements;
        }

        int number = Document.Footnotes.Count + 1;
        Document.Footnotes.Add(new List<MdBlock>());
        if (content != null && part != null)
        {
            var blocks = ReadBlocks(content, part);
            if (blocks.FirstOrDefault() is MdParagraph { Inlines.Count: > 0 } first && first.Inlines[0].Kind == AtomKind.Text)
            {
                first.Inlines[0].Text = first.Inlines[0].Text.TrimStart();
                if (first.Inlines[0].Text.Length == 0)
                    first.Inlines.RemoveAt(0);
            }
            Document.Footnotes[number - 1] = blocks;
        }
        return new Atom { Kind = AtomKind.FootnoteRef, Footnote = number };
    }

    // ---------------------------------------------------------------- images

    private List<Atom> ReadImages(Paragraph p, OpenXmlPart part)
    {
        // Reading inlines also registers footnotes, so only do it when there is a picture.
        if (!p.Descendants().Any(e => e is Drawing or Picture))
            return new List<Atom>();
        return ReadInlines(p, part).Where(a => a.Kind == AtomKind.Image).ToList();
    }

    private void ReadDrawing(Drawing drawing, InlineState st, bool bold, bool italic, bool strike)
    {
        var blip = drawing.Descendants<A.Blip>().FirstOrDefault();
        if (blip == null)
            return;
        var docPr = drawing.Descendants<DW.DocProperties>().FirstOrDefault();

        string? src = null;
        if (blip.Embed?.Value is { } rid && TryGetPart(st.Part, rid) is ImagePart ip)
            src = RegisterMedia(ip, docPr?.Name?.Value);
        else if (blip.Link?.Value is { } lid)
            src = st.Part.ExternalRelationships.FirstOrDefault(r => r.Id == lid)?.Uri.OriginalString;
        if (src == null)
            return;

        st.Atoms.Add(new Atom
        {
            Kind = AtomKind.Image,
            Text = docPr?.Description?.Value ?? string.Empty,
            Title = docPr?.Title?.Value,
            Src = src,
            Url = st.CurrentLink().Url,
            Bold = bold,
            Italic = italic,
            Strike = strike,
        });
    }

    private void ReadVmlPicture(Picture pict, InlineState st)
    {
        var data = pict.Descendants<V.ImageData>().FirstOrDefault();
        if (data?.RelationshipId?.Value is not { } rid || TryGetPart(st.Part, rid) is not ImagePart ip)
            return;
        st.Atoms.Add(new Atom { Kind = AtomKind.Image, Text = data.Title?.Value ?? string.Empty, Src = RegisterMedia(ip, null) });
    }

    private static OpenXmlPart? TryGetPart(OpenXmlPart owner, string id)
    {
        try
        {
            return owner.GetPartById(id);
        }
        catch (ArgumentOutOfRangeException)
        {
            return null;
        }
        catch (KeyNotFoundException)
        {
            return null;
        }
    }

    private string RegisterMedia(ImagePart part, string? name)
    {
        byte[] data;
        using (var s = part.GetStream(FileMode.Open, FileAccess.Read))
        using (var ms = new MemoryStream())
        {
            s.CopyTo(ms);
            data = ms.ToArray();
        }

        string hash = Sha256Hex(data);
        if (_mediaByHash.TryGetValue(hash, out var existing))
            return existing;

        string? url = null;
        // The file is written to the unescaped name, so that one has to be safe too (%2e%2e, %5C, %3A).
        if (LooksLikeRelativeImagePath(name) && LooksLikeRelativeImagePath(SafeUnescape(name!)))
        {
            string candidate = name!.Replace('\\', '/');
            if (!_usedMediaPaths.Contains(candidate))
                url = candidate;
        }
        if (url == null)
        {
            string ext = ImageInfo.ExtensionForContentType(part.ContentType);
            string folder = _settings.MediaFolder.Trim().Trim('/', '\\').Replace('\\', '/');
            do
            {
                _imageCounter++;
                url = (folder.Length > 0 ? folder + "/" : string.Empty) + $"image{_imageCounter}.{ext}";
            }
            while (_usedMediaPaths.Contains(url));
        }

        _usedMediaPaths.Add(url);
        _mediaByHash[hash] = url;
        Media.Add(new MediaFile(SafeUnescape(url), data));
        return url;
    }

    private static string SafeUnescape(string url)
    {
        try
        {
            return Uri.UnescapeDataString(url);
        }
        catch (UriFormatException)
        {
            return url;
        }
    }

    private static bool LooksLikeRelativeImagePath(string? name)
    {
        if (name == null || string.IsNullOrWhiteSpace(name) || name.Contains("://") || name.Contains(':') || name.StartsWith('/') || name.StartsWith('\\'))
            return false;
        if (name.Split('/', '\\').Any(seg => seg == ".."))
            return false;
        if (name.IndexOfAny(Path.GetInvalidPathChars()) >= 0 || name.IndexOfAny(new[] { '*', '?', '"', '<', '>', '|' }) >= 0)
            return false;
        return ImageExtensions.Contains(Path.GetExtension(name));
    }
}
