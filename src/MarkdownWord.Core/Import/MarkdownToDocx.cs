using DocumentFormat.OpenXml.Packaging;
using Markdig;
using Markdig.Extensions.EmphasisExtras;
using MarkdownWord.Core.Import;

namespace MarkdownWord.Core;

public sealed class ImportOptions
{
    /// <summary>Directory of the .md file; relative image paths are resolved against it.</summary>
    public string? BaseDirectory { get; init; }

    public ConversionSettings Settings { get; init; } = new();
}

/// <summary>Converts Markdown text into a .docx package.</summary>
public static class MarkdownToDocx
{
    internal static readonly MarkdownPipeline Pipeline = new MarkdownPipelineBuilder()
        .UseYamlFrontMatter()
        .UsePipeTables()
        .UseFootnotes()
        .UseEmphasisExtras(EmphasisExtraOptions.Strikethrough)
        .UseMathematics()
        .UseAutoLinks()
        .Build();

    public static void Convert(string markdown, Stream output, ImportOptions? options = null)
    {
        new DocxBuilder(markdown, options ?? new ImportOptions()).Build(output);
    }

    public static byte[] Convert(string markdown, ImportOptions? options = null)
    {
        using var ms = new MemoryStream();
        Convert(markdown, ms, options);
        return ms.ToArray();
    }

    /// <summary>Converts to Flat OPC XML, the format Word's Range.InsertXML accepts.</summary>
    public static string ConvertToFlatOpc(string markdown, ImportOptions? options = null)
    {
        using var ms = new MemoryStream();
        Convert(markdown, ms, options);
        ms.Position = 0;
        using var doc = WordprocessingDocument.Open(ms, false);
        return doc.ToFlatOpcString();
    }

    public static void ConvertFile(string markdownPath, string docxPath, ConversionSettings? settings = null)
    {
        string md = File.ReadAllText(markdownPath);
        var options = new ImportOptions
        {
            BaseDirectory = Path.GetDirectoryName(Path.GetFullPath(markdownPath)),
            Settings = settings ?? new ConversionSettings(),
        };
        using var fs = File.Create(docxPath);
        Convert(md, fs, options);
    }
}
