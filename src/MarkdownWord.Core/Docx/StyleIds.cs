namespace MarkdownWord.Core.Docx;

/// <summary>Style ids used in documents generated from Markdown.</summary>
internal static class StyleIds
{
    public const string Normal = "Normal";
    public const string Title = "Title";
    public const string ListParagraph = "ListParagraph";
    public const string CodeBlock = "CodeBlock";
    public const string InlineCode = "InlineCode";
    public const string BlockQuote = "BlockQuote";
    public const string Metadata = "Metadata";
    public const string HorizontalLine = "HorizontalLine";
    public const string HtmlBlock = "HtmlBlock";
    public const string HtmlInline = "HtmlInline";
    public const string RawMarkdown = "RawMarkdown";
    public const string Hyperlink = "Hyperlink";
    public const string FootnoteText = "FootnoteText";
    public const string FootnoteReference = "FootnoteReference";
    public const string MarkdownTable = "MarkdownTable";

    public static string Heading(int level) => "Heading" + level;
}

/// <summary>Style names (as stored in w:name) the reader recognizes.</summary>
internal static class StyleNames
{
    public const string CodeBlock = "Code Block";
    public const string InlineCode = "Inline Code";
    public const string BlockQuote = "Block Quote";
    public const string Metadata = "Metadata";
    public const string HorizontalLine = "Horizontal Line";
    public const string HtmlBlock = "HTML Block";
    public const string HtmlInline = "HTML Inline";
    public const string RawMarkdown = "Raw Markdown";

    /// <summary>Tag prefix of the content control that carries a code block's language.</summary>
    public const string CodeLanguageTagPrefix = "mdw:code:";
}
