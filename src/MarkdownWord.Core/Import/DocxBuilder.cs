using System.Security;
using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Markdig;
using Markdig.Extensions.Footnotes;
using Markdig.Extensions.Mathematics;
using Markdig.Extensions.Tables;
using Markdig.Extensions.Yaml;
using Markdig.Syntax;
using Markdig.Syntax.Inlines;
using MarkdownWord.Core.Docx;
using MdFootnote = Markdig.Extensions.Footnotes.Footnote;
using MdTable = Markdig.Extensions.Tables.Table;
using MdTableCell = Markdig.Extensions.Tables.TableCell;
using MdTableRow = Markdig.Extensions.Tables.TableRow;
using WFootnote = DocumentFormat.OpenXml.Wordprocessing.Footnote;
using WTable = DocumentFormat.OpenXml.Wordprocessing.Table;
using WTableCell = DocumentFormat.OpenXml.Wordprocessing.TableCell;
using WTableRow = DocumentFormat.OpenXml.Wordprocessing.TableRow;

namespace MarkdownWord.Core.Import;

/// <summary>Walks the Markdig syntax tree and emits WordprocessingML.</summary>
internal sealed class DocxBuilder
{
    // A4, 2.5 cm margins
    internal const int TextWidthTwips = 11906 - 2 * 1417;
    private const long EmuPerTwip = 635;
    private const int IndentStep = 720;

    private readonly string _md;
    private readonly ImportOptions _options;

    private MainDocumentPart _main = null!;
    private FootnotesPart _footnotes = null!;
    private OpenXmlPart _part = null!;

    private readonly List<(int NumId, int AbstractId, int Level, int Start)> _nums = new();
    private int _nextFootnoteId = 1;
    private uint _nextDocPrId = 1;
    private NumberingProperties? _pendingNum;
    private bool _italicParagraph;

    private readonly record struct Ctx(int ListLevel, int Indent, int QuoteLevel, bool Footnote)
    {
        public static Ctx Root => new(-1, 0, 0, false);
    }

    private readonly record struct RunFmt(bool Bold, bool Italic, bool Strike, string? CharStyle)
    {
        public static RunFmt Style(string style) => new(false, false, false, style);
    }

    public DocxBuilder(string markdown, ImportOptions options)
    {
        _md = markdown.Replace("\r\n", "\n").Replace('\r', '\n');
        _options = options;
    }

    public void Build(Stream output)
    {
        var mdDoc = Markdown.Parse(_md, MarkdownToDocx.Pipeline);

        using var doc = WordprocessingDocument.Create(output, WordprocessingDocumentType.Document);
        _main = doc.AddMainDocumentPart();
        _part = _main;

        var stylesPart = _main.AddNewPart<StyleDefinitionsPart>();
        using (var s = stylesPart.GetStream(FileMode.Create))
        {
            var bytes = Encoding.UTF8.GetBytes(StylesXml.Build());
            s.Write(bytes, 0, bytes.Length);
        }

        var settingsPart = _main.AddNewPart<DocumentSettingsPart>();
        settingsPart.Settings = new Settings(
            new FootnoteDocumentWideProperties(
                new FootnoteSpecialReference { Id = -1 },
                new FootnoteSpecialReference { Id = 0 }),
            new Compatibility(new CompatibilitySetting
            {
                Name = CompatSettingNameValues.CompatibilityMode,
                Uri = "http://schemas.microsoft.com/office/word",
                Val = "15",
            }));

        _footnotes = _main.AddNewPart<FootnotesPart>();
        _footnotes.Footnotes = new Footnotes(
            SpecialFootnote(-1, FootnoteEndnoteValues.Separator, new SeparatorMark()),
            SpecialFootnote(0, FootnoteEndnoteValues.ContinuationSeparator, new ContinuationSeparatorMark()));

        var body = new Body();
        var elements = new List<OpenXmlElement>();
        RenderBlocks(mdDoc, Ctx.Root, elements);
        body.Append(elements);
        body.Append(new SectionProperties(
            new PageSize { Width = 11906, Height = 16838 },
            new PageMargin { Top = 1417, Right = 1417, Bottom = 1134, Left = 1417, Header = 708, Footer = 708, Gutter = 0 }));
        _main.Document = new Document(body);

        if (_nums.Count > 0)
            _main.AddNewPart<NumberingDefinitionsPart>().Numbering = BuildNumbering();
    }

    private static WFootnote SpecialFootnote(int id, FootnoteEndnoteValues type, OpenXmlElement mark) =>
        new(new Paragraph(
            new ParagraphProperties(new SpacingBetweenLines { After = "0", Line = "240", LineRule = LineSpacingRuleValues.Auto }),
            new Run(mark)))
        { Type = type, Id = id };

    // ---------------------------------------------------------------- blocks

    private void RenderBlocks(ContainerBlock container, Ctx ctx, List<OpenXmlElement> output)
    {
        foreach (var block in container)
            RenderBlock(block, ctx, output);
    }

    private void RenderBlock(Block block, Ctx ctx, List<OpenXmlElement> output)
    {
        switch (block)
        {
            case YamlFrontMatterBlock yaml:
                foreach (var line in YamlLines(yaml))
                    output.Add(TextParagraph(StyleIds.Metadata, ctx, line, null));
                break;

            case HeadingBlock heading:
            {
                var p = NewParagraph(StyleIds.Heading(Compat.Clamp(heading.Level, 1, 6)), ctx);
                RenderInlines(heading.Inline, p, default);
                output.Add(p);
                break;
            }

            case ParagraphBlock para:
            {
                string? style = ParagraphStyle(ctx);
                var p = NewParagraph(style, ctx);
                // The quote style is italic: emphasis inside it is set upright.
                _italicParagraph = style == StyleIds.BlockQuote;
                RenderInlines(para.Inline, p, default);
                _italicParagraph = false;
                output.Add(p);
                break;
            }

            case ThematicBreakBlock:
                output.Add(NewParagraph(StyleIds.HorizontalLine, ctx));
                break;

            case MathBlock:
                output.Add(RawParagraph(Source(block), ctx));
                break;

            case CodeBlock code:
                RenderCodeBlock(code, ctx, output);
                break;

            case HtmlBlock html:
                foreach (var line in Lines(html))
                    output.Add(TextParagraph(StyleIds.HtmlBlock, ctx, line, null));
                break;

            case QuoteBlock quote:
                RenderBlocks(quote, ctx with { QuoteLevel = ctx.QuoteLevel + 1 }, output);
                break;

            case ListBlock list:
                RenderList(list, ctx, output);
                break;

            case MdTable table:
                output.Add(TableElement(table, ctx));
                break;

            case FootnoteGroup:
            case LinkReferenceDefinitionGroup:
            case LinkReferenceDefinition:
            case BlankLineBlock:
                break;

            case ContainerBlock container:
                RenderBlocks(container, ctx, output);
                break;

            default:
                string raw = Source(block);
                if (raw.Length > 0)
                    output.Add(RawParagraph(raw, ctx));
                break;
        }
    }

    private static string? ParagraphStyle(Ctx ctx) =>
        ctx.QuoteLevel > 0 ? StyleIds.BlockQuote
        : ctx.Footnote ? StyleIds.FootnoteText
        : ctx.ListLevel >= 0 ? StyleIds.ListParagraph
        : null;

    private Paragraph NewParagraph(string? styleId, Ctx ctx)
    {
        var pPr = new ParagraphProperties();
        if (styleId != null)
            pPr.ParagraphStyleId = new ParagraphStyleId { Val = styleId };

        if (_pendingNum != null)
        {
            pPr.NumberingProperties = _pendingNum;
            _pendingNum = null;
        }
        else
        {
            int styleIndent = styleId switch
            {
                StyleIds.BlockQuote or StyleIds.ListParagraph => IndentStep,
                _ => 0,
            };
            int indent = ctx.Indent + (styleId == StyleIds.BlockQuote ? IndentStep * ctx.QuoteLevel : 0);
            if (indent != styleIndent)
                pPr.Indentation = new Indentation { Left = indent.ToString(), FirstLine = "0" };
        }

        return pPr.HasChildren ? new Paragraph(pPr) : new Paragraph();
    }

    private Paragraph TextParagraph(string? styleId, Ctx ctx, string text, string? charStyle)
    {
        var p = NewParagraph(styleId, ctx);
        AddRun(p, text, new RunFmt(false, false, false, charStyle));
        return p;
    }

    /// <summary>Content we cannot represent natively yet is kept verbatim as "Raw Markdown".</summary>
    private Paragraph RawParagraph(string raw, Ctx ctx)
    {
        var p = NewParagraph(ParagraphStyle(ctx), ctx);
        var lines = raw.TrimEnd('\n').Split('\n');
        var run = new Run(new RunProperties(new RunStyle { Val = StyleIds.RawMarkdown }));
        for (int i = 0; i < lines.Length; i++)
        {
            if (i > 0)
                run.Append(new Break());
            AppendText(run, lines[i]);
        }
        p.Append(run);
        return p;
    }

    private void RenderCodeBlock(CodeBlock code, Ctx ctx, List<OpenXmlElement> output)
    {
        var lines = Lines(code);
        if (lines.Count == 0)
            lines.Add(string.Empty);

        var paragraphs = new List<OpenXmlElement>();
        foreach (var line in lines)
        {
            var p = NewParagraph(StyleIds.CodeBlock, ctx);
            AddRun(p, line, default);
            paragraphs.Add(p);
        }

        // The language has no Word equivalent; a content control carries it.
        string? lang = (code as FencedCodeBlock)?.Info;
        if (string.IsNullOrWhiteSpace(lang))
        {
            output.AddRange(paragraphs);
            return;
        }

        output.Add(new SdtBlock(
            new SdtProperties(
                new SdtAlias { Val = "Code: " + lang },
                new Tag { Val = StyleNames.CodeLanguageTagPrefix + lang }),
            new SdtContentBlock(paragraphs)));
    }

    private void RenderList(ListBlock list, Ctx ctx, List<OpenXmlElement> output)
    {
        int level = Math.Min(ctx.ListLevel + 1, 8);
        int start = 1;
        if (list.IsOrdered && int.TryParse(list.OrderedStart, out int s))
            start = s;

        int numId = _nums.Count + 1;
        _nums.Add((numId, list.IsOrdered ? 1 : 0, level, start));

        var inner = ctx with { ListLevel = level, Indent = IndentStep * (level + 1) };
        foreach (var block in list)
        {
            if (block is not ListItemBlock item)
                continue;

            _pendingNum = new NumberingProperties(
                new NumberingLevelReference { Val = level },
                new NumberingId { Val = numId });

            if (item.Count == 0 || item[0] is not (ParagraphBlock or HeadingBlock))
                output.Add(NewParagraph(ParagraphStyle(inner), inner));

            RenderBlocks(item, inner, output);
            _pendingNum = null;
        }
    }

    private WTable TableElement(MdTable table, Ctx ctx)
    {
        int cols = Math.Max(1, table.OfType<MdTableRow>().Select(r => r.Count).DefaultIfEmpty(0).Max());
        cols = Math.Max(cols, table.ColumnDefinitions.Count(c => c != null));

        var tblPr = new TableProperties(
            new TableStyle { Val = StyleIds.MarkdownTable },
            new TableWidth { Width = "0", Type = TableWidthUnitValues.Auto });
        if (ctx.Indent > 0)
            tblPr.TableIndentation = new TableIndentation { Width = ctx.Indent, Type = TableWidthUnitValues.Dxa };
        tblPr.TableLook = new TableLook
        {
            Val = "04A0",
            FirstRow = true,
            LastRow = false,
            FirstColumn = false,
            LastColumn = false,
            NoHorizontalBand = true,
            NoVerticalBand = true,
        };

        var tbl = new WTable(tblPr);
        var grid = new TableGrid();
        int colWidth = (TextWidthTwips - ctx.Indent) / cols;
        for (int c = 0; c < cols; c++)
            grid.Append(new GridColumn { Width = colWidth.ToString() });
        tbl.Append(grid);

        bool first = true;
        foreach (var rowBlock in table)
        {
            if (rowBlock is not MdTableRow row)
                continue;
            var tr = new WTableRow();
            if (first)
                tr.Append(new TableRowProperties(new TableHeader()));
            first = false;

            for (int c = 0; c < cols; c++)
            {
                var tc = new WTableCell(new TableCellProperties(new TableCellWidth { Width = "0", Type = TableWidthUnitValues.Auto }));
                var p = new Paragraph();
                var jc = c < table.ColumnDefinitions.Count ? table.ColumnDefinitions[c]?.Alignment : null;
                if (jc != null)
                {
                    p.Append(new ParagraphProperties(new Justification
                    {
                        Val = jc switch
                        {
                            TableColumnAlign.Center => JustificationValues.Center,
                            TableColumnAlign.Right => JustificationValues.Right,
                            _ => JustificationValues.Left,
                        },
                    }));
                }

                if (c < row.Count && row[c] is MdTableCell cell)
                {
                    bool firstPara = true;
                    foreach (var cellBlock in cell)
                    {
                        if (cellBlock is not LeafBlock { Inline: { } inl })
                            continue;
                        if (!firstPara)
                            p.Append(new Run(new Break()));
                        RenderInlines(inl, p, default);
                        firstPara = false;
                    }
                }

                tc.Append(p);
                tr.Append(tc);
            }
            tbl.Append(tr);
        }
        return tbl;
    }

    // ---------------------------------------------------------------- inlines

    private void RenderInlines(ContainerInline? container, OpenXmlElement parent, RunFmt fmt)
    {
        if (container == null)
            return;
        foreach (var inline in container)
            RenderInline(inline, parent, fmt);
    }

    private void RenderInline(Inline inline, OpenXmlElement parent, RunFmt fmt)
    {
        switch (inline)
        {
            case LiteralInline lit:
                AddRun(parent, lit.Content.ToString(), fmt);
                break;

            case EmphasisInline em:
            {
                var f = em.DelimiterChar == '~' ? fmt with { Strike = true }
                    : em.DelimiterCount >= 2 ? fmt with { Bold = true }
                    : fmt with { Italic = true };
                RenderInlines(em, parent, f);
                break;
            }

            case CodeInline code:
                AddRun(parent, code.Content, fmt with { CharStyle = StyleIds.InlineCode });
                break;

            case LineBreakInline br:
                if (br.IsHard)
                    parent.Append(new Run(new Break()));
                else
                    AddRun(parent, " ", fmt);
                break;

            case FootnoteLink fl:
                if (!fl.IsBackLink)
                    AddFootnote(parent, fl.Footnote);
                break;

            case MathInline:
                AddRun(parent, Source(inline), RunFmt.Style(StyleIds.RawMarkdown));
                break;

            case LinkInline { IsImage: true } image:
                AddImage(parent, image);
                break;

            case LinkInline link:
                AddHyperlink(parent, link.GetDynamicUrl?.Invoke() ?? link.Url ?? string.Empty, link.Title,
                    hl => RenderInlines(link, hl, fmt with { CharStyle = StyleIds.Hyperlink }));
                break;

            case AutolinkInline auto:
                AddHyperlink(parent, auto.IsEmail ? "mailto:" + auto.Url : auto.Url, null,
                    hl => AddRun(hl, auto.Url, fmt with { CharStyle = StyleIds.Hyperlink }));
                break;

            case HtmlInline html:
                AddRun(parent, html.Tag, RunFmt.Style(StyleIds.HtmlInline));
                break;

            case HtmlEntityInline entity:
                AddRun(parent, entity.Transcoded.ToString(), fmt);
                break;

            case ContainerInline container:
                RenderInlines(container, parent, fmt);
                break;

            default:
                AddRun(parent, Source(inline), RunFmt.Style(StyleIds.RawMarkdown));
                break;
        }
    }

    private void AddRun(OpenXmlElement parent, string text, RunFmt fmt)
    {
        if (string.IsNullOrEmpty(text))
            return;

        var run = new Run();
        var rPr = new RunProperties();
        if (fmt.CharStyle != null)
            rPr.RunStyle = new RunStyle { Val = fmt.CharStyle };
        if (fmt.Bold)
            rPr.Bold = new Bold();
        if (fmt.Italic)
            rPr.Italic = _italicParagraph ? new Italic { Val = false } : new Italic();
        if (fmt.Strike)
            rPr.Strike = new Strike();
        if (rPr.HasChildren)
            run.Append(rPr);
        AppendText(run, text);
        parent.Append(run);
    }

    private static void AppendText(Run run, string text)
    {
        var parts = text.Split('\t');
        for (int i = 0; i < parts.Length; i++)
        {
            if (i > 0)
                run.Append(new TabChar());
            if (parts[i].Length > 0)
                run.Append(new Text(parts[i]) { Space = SpaceProcessingModeValues.Preserve });
        }
    }

    private void AddHyperlink(OpenXmlElement parent, string url, string? title, Action<OpenXmlElement> renderContent)
    {
        var hl = new Hyperlink { History = true };
        if (url.StartsWith('#'))
        {
            hl.Anchor = url[1..];
        }
        else
        {
            try
            {
                var rel = _part.AddHyperlinkRelationship(new Uri(url, UriKind.RelativeOrAbsolute), true);
                hl.Id = rel.Id;
            }
            catch (UriFormatException)
            {
                renderContent(parent);
                return;
            }
        }
        if (!string.IsNullOrEmpty(title))
            hl.Tooltip = title;
        renderContent(hl);
        parent.Append(hl);
    }

    private void AddFootnote(OpenXmlElement parent, MdFootnote footnote)
    {
        int id = _nextFootnoteId++;

        var savedPart = _part;
        var savedPending = _pendingNum;
        bool savedItalic = _italicParagraph;
        _part = _footnotes;
        _pendingNum = null;
        _italicParagraph = false;
        var elements = new List<OpenXmlElement>();
        RenderBlocks(footnote, new Ctx(-1, 0, 0, true), elements);
        _part = savedPart;
        _pendingNum = savedPending;
        _italicParagraph = savedItalic;

        if (elements.Count == 0 || elements[0] is not Paragraph)
            elements.Insert(0, new Paragraph(new ParagraphProperties(new ParagraphStyleId { Val = StyleIds.FootnoteText })));

        var first = (Paragraph)elements[0];
        var refRun = new Run(new RunProperties(new RunStyle { Val = StyleIds.FootnoteReference }), new FootnoteReferenceMark());
        var spaceRun = new Run(new Text(" ") { Space = SpaceProcessingModeValues.Preserve });
        if (first.ParagraphProperties is { } pPr)
        {
            pPr.InsertAfterSelf(spaceRun);
            pPr.InsertAfterSelf(refRun);
        }
        else
        {
            first.PrependChild(spaceRun);
            first.PrependChild(refRun);
        }

        _footnotes.Footnotes!.Append(new WFootnote(elements) { Id = id });
        parent.Append(new Run(
            new RunProperties(new RunStyle { Val = StyleIds.FootnoteReference }),
            new FootnoteReference { Id = id }));
    }

    private void AddImage(OpenXmlElement parent, LinkInline link)
    {
        string url = link.GetDynamicUrl?.Invoke() ?? link.Url ?? string.Empty;
        byte[]? data = TryLoadImage(url);
        var info = data == null ? null : ImageInfo.TryRead(data);
        if (data == null || info == null)
        {
            AddRun(parent, Source(link), RunFmt.Style(StyleIds.RawMarkdown));
            return;
        }

        ImagePart imagePart = _part switch
        {
            MainDocumentPart m => m.AddImagePart(info.Value.ContentType),
            FootnotesPart f => f.AddImagePart(info.Value.ContentType),
            _ => throw new InvalidOperationException("Unexpected part"),
        };
        using (var ms = new MemoryStream(data))
            imagePart.FeedData(ms);
        string relId = _part.GetIdOfPart(imagePart);

        long cx = (long)(info.Value.Width * 914400.0 / info.Value.DpiX);
        long cy = (long)(info.Value.Height * 914400.0 / info.Value.DpiY);
        long max = TextWidthTwips * EmuPerTwip;
        if (cx > max)
        {
            cy = cy * max / cx;
            cx = max;
        }

        // The source path is remembered in the picture name so saving can reuse it.
        string name = url.StartsWith("data:", StringComparison.OrdinalIgnoreCase) ? "Picture " + _nextDocPrId : url;
        parent.Append(new Run(new Drawing(DrawingXml(relId, cx, cy, _nextDocPrId++, name, PlainText(link), link.Title))));
    }

    private byte[]? TryLoadImage(string url)
    {
        try
        {
            if (url.StartsWith("data:", StringComparison.OrdinalIgnoreCase))
            {
                int comma = url.IndexOf(',');
                if (comma > 0 && url[..comma].EndsWith(";base64", StringComparison.OrdinalIgnoreCase))
                    return Convert.FromBase64String(url[(comma + 1)..]);
                return null;
            }

            string? path = ResolveImagePath(url, _options.BaseDirectory);
            return path != null && File.Exists(path) ? File.ReadAllBytes(path) : null;
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException or FormatException or ArgumentException)
        {
            return null;
        }
    }

    /// <summary>
    /// Returns the file to load, or null to keep the image as Markdown. Absolute paths must start with a
    /// drive letter: opening \\server\... would send the user's Windows credentials to that server.
    /// Only looks at the text, because on .NET Framework even Path.GetFullPath can access the path (8.3 names).
    /// </summary>
    internal static string? ResolveImagePath(string url, string? baseDirectory)
    {
        string path;
        if (Uri.TryCreate(url, UriKind.Absolute, out var abs) && abs.Scheme.Length > 1)
        {
            if (!abs.IsFile)
                return null; // remote images are kept as Markdown
            path = abs.LocalPath;
        }
        else
        {
            path = Uri.UnescapeDataString(url);
            if (!Path.IsPathRooted(path))
                return baseDirectory == null ? null : Path.Combine(baseDirectory, path);
        }
        return IsDrivePath(path) ? path : null;
    }

    private static bool IsDrivePath(string path) =>
        path.Length > 2 && path[0] is (>= 'A' and <= 'Z') or (>= 'a' and <= 'z')
        && path[1] == ':' && path[2] is '\\' or '/';

    private static string DrawingXml(string relId, long cx, long cy, uint id, string name, string alt, string? title)
    {
        string esc(string s) => SecurityElement.Escape(s) ?? string.Empty;
        string titleAttr = title == null || title.Length == 0 ? string.Empty : $" title=\"{esc(title)}\"";
        return $"""
            <w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="{cx}" cy="{cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="{id}" name="{esc(name)}" descr="{esc(alt)}"{titleAttr}/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="{esc(name)}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="{relId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>
            """;
    }

    // ---------------------------------------------------------------- numbering

    private static readonly string[] BulletChars = { "•", "◦", "▪" };

    private Numbering BuildNumbering()
    {
        var numbering = new Numbering();
        numbering.Append(AbstractNumbering(0, bullet: true));
        numbering.Append(AbstractNumbering(1, bullet: false));
        foreach (var (numId, abstractId, level, start) in _nums)
        {
            var num = new NumberingInstance(new AbstractNumId { Val = abstractId }) { NumberID = numId };
            num.Append(new LevelOverride(new StartOverrideNumberingValue { Val = start }) { LevelIndex = level });
            numbering.Append(num);
        }
        return numbering;
    }

    private static AbstractNum AbstractNumbering(int id, bool bullet)
    {
        var an = new AbstractNum(new MultiLevelType { Val = MultiLevelValues.HybridMultilevel }) { AbstractNumberId = id };
        for (int i = 0; i < 9; i++)
        {
            an.Append(new Level(
                new StartNumberingValue { Val = 1 },
                new NumberingFormat { Val = bullet ? NumberFormatValues.Bullet : NumberFormatValues.Decimal },
                new LevelText { Val = bullet ? BulletChars[i % 3] : $"%{i + 1}." },
                new LevelJustification { Val = LevelJustificationValues.Left },
                new PreviousParagraphProperties(new Indentation { Left = (IndentStep * (i + 1)).ToString(), Hanging = "360" }))
            { LevelIndex = i });
        }
        return an;
    }

    // ---------------------------------------------------------------- helpers

    private string Source(MarkdownObject obj)
    {
        var span = obj.Span;
        if (span.IsEmpty || span.Start < 0 || span.Start + span.Length > _md.Length)
            return string.Empty;
        return _md.Substring(span.Start, span.Length);
    }

    private static List<string> Lines(LeafBlock block)
    {
        var result = new List<string>();
        var lines = block.Lines;
        for (int i = 0; i < lines.Count; i++)
            result.Add(lines.Lines[i].Slice.ToString());
        return result;
    }

    private static IEnumerable<string> YamlLines(YamlFrontMatterBlock yaml)
    {
        var lines = Lines(yaml);
        if (lines.Count > 0 && lines[0].Trim() == "---")
            lines.RemoveAt(0);
        if (lines.Count > 0 && lines[^1].Trim() is "---" or "...")
            lines.RemoveAt(lines.Count - 1);
        return lines;
    }

    private static string PlainText(ContainerInline container)
    {
        var sb = new StringBuilder();
        foreach (var inline in container.Descendants())
        {
            switch (inline)
            {
                case LiteralInline lit: sb.Append(lit.Content.ToString()); break;
                case CodeInline code: sb.Append(code.Content); break;
                case LineBreakInline: sb.Append(' '); break;
            }
        }
        return sb.ToString();
    }
}
