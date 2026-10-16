namespace MarkdownWord.Core;

public enum CodeFenceStyle
{
    Backticks,
    Tildes,
}

/// <summary>
/// User-facing conversion options (mirrors the Settings dialog).
/// Defaults match the documented defaults.
/// </summary>
public sealed class ConversionSettings
{
    /// <summary>False (default): soft-wrap paragraphs at <see cref="WrapColumn"/> characters.</summary>
    public bool KeepParagraphOnSingleLine { get; set; }

    public int WrapColumn { get; set; } = 80;

    /// <summary>False (default): an empty line is written between list items.</summary>
    public bool NoEmptyLinesBetweenListItems { get; set; }

    /// <summary>False (default): 4 spaces for nested lists / continuation; true: 2 spaces.</summary>
    public bool CompactIndent { get; set; }

    public CodeFenceStyle CodeFence { get; set; } = CodeFenceStyle.Backticks;

    /// <summary>Keep raw block and inline HTML in the Markdown output.</summary>
    public bool PreserveHtml { get; set; }

    /// <summary>Folder (relative to the .md file) that receives embedded images on save.</summary>
    public string MediaFolder { get; set; } = "media";

    public ConversionSettings Clone() => (ConversionSettings)MemberwiseClone();
}
