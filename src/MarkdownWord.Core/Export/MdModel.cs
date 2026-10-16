namespace MarkdownWord.Core.Export;

// Intermediate Markdown model the DOCX reader produces and the writer serializes.

internal enum AtomKind
{
    Text,
    Code,
    Break,
    FootnoteRef,
    Image,
    Raw,
    Html,
}

internal sealed class Atom
{
    public AtomKind Kind { get; init; }
    public string Text { get; set; } = string.Empty;
    public bool Bold { get; set; }
    public bool Italic { get; set; }
    public bool Strike { get; set; }
    public string? Url { get; set; }
    public string? Title { get; set; }
    public int Footnote { get; init; }

    /// <summary>Image source (for <see cref="AtomKind.Image"/>; Text holds the alt text).</summary>
    public string? Src { get; init; }

    public bool SameFormat(Atom o) =>
        Bold == o.Bold && Italic == o.Italic && Strike == o.Strike && Url == o.Url && Title == o.Title;

    public Atom With(string text) => new()
    {
        Kind = Kind,
        Text = text,
        Bold = Bold,
        Italic = Italic,
        Strike = Strike,
        Url = Url,
        Title = Title,
        Footnote = Footnote,
    };
}

internal abstract class MdBlock
{
}

internal sealed class MdParagraph : MdBlock
{
    public List<Atom> Inlines { get; } = new();
}

internal sealed class MdHeading : MdBlock
{
    public int Level { get; init; }
    public List<Atom> Inlines { get; } = new();
}

internal sealed class MdCode : MdBlock
{
    public string? Language { get; init; }
    public List<string> Lines { get; } = new();
}

internal sealed class MdQuote : MdBlock
{
    public List<MdBlock> Blocks { get; } = new();
}

internal sealed class MdList : MdBlock
{
    public bool Ordered { get; init; }
    public int Start { get; init; } = 1;
    public List<MdListItem> Items { get; } = new();
}

internal sealed class MdListItem
{
    public List<MdBlock> Blocks { get; } = new();
}

internal enum MdAlign
{
    None,
    Left,
    Center,
    Right,
}

internal sealed class MdTable : MdBlock
{
    public List<MdAlign> Aligns { get; } = new();
    public List<List<List<Atom>>> Rows { get; } = new();
}

internal sealed class MdRule : MdBlock
{
}

internal sealed class MdHtml : MdBlock
{
    public List<string> Lines { get; } = new();
}

internal sealed class MdDocument
{
    public List<string> FrontMatter { get; } = new();
    public List<MdBlock> Blocks { get; } = new();
    public List<List<MdBlock>> Footnotes { get; } = new();
}
