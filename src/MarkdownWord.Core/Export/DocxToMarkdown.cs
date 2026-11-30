using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using MarkdownWord.Core.Export;

namespace MarkdownWord.Core;

/// <summary>An embedded image that has to be written next to the Markdown file.</summary>
/// <param name="RelativePath">File system path relative to the .md file (forward slashes).</param>
public sealed record MediaFile(string RelativePath, byte[] Data);

public sealed class MarkdownExportResult
{
    public required string Markdown { get; init; }
    public required IReadOnlyList<MediaFile> Media { get; init; }
}

/// <summary>Converts a .docx package (or Word's Flat OPC XML) into Markdown.</summary>
public static class DocxToMarkdown
{
    private static OpenSettings ReadSettings => new()
    {
        MarkupCompatibilityProcessSettings = new MarkupCompatibilityProcessSettings(
            MarkupCompatibilityProcessMode.ProcessAllParts, FileFormatVersions.Microsoft365),
    };

    public static MarkdownExportResult Convert(Stream docx, ConversionSettings? settings = null)
    {
        using var doc = WordprocessingDocument.Open(docx, false, ReadSettings);
        return Convert(doc, settings ?? new ConversionSettings());
    }

    /// <summary>Converts the Flat OPC XML Word returns from Range.WordOpenXML.</summary>
    public static MarkdownExportResult ConvertFlatOpc(string flatOpcXml, ConversionSettings? settings = null)
    {
        using var doc = WordprocessingDocument.FromFlatOpcString(flatOpcXml);
        return Convert(doc, settings ?? new ConversionSettings());
    }

    public static void ConvertFile(string docxPath, string markdownPath, ConversionSettings? settings = null)
    {
        MarkdownExportResult result;
        using (var fs = File.OpenRead(docxPath))
            result = Convert(fs, settings);
        WriteResult(result, markdownPath);
    }

    /// <summary>Writes the Markdown text and its media files next to it.</summary>
    public static void WriteResult(MarkdownExportResult result, string markdownPath)
    {
        string dir = Path.GetDirectoryName(Path.GetFullPath(markdownPath))!;
        string root = dir.TrimEnd('\\', '/') + Path.DirectorySeparatorChar; // "C:\docs" must not match "C:\docs-x"
        foreach (var media in result.Media)
        {
            string target = Path.GetFullPath(Path.Combine(dir, media.RelativePath));
            if (!target.StartsWith(root, StringComparison.OrdinalIgnoreCase))
                continue; // never write outside the document folder
            Directory.CreateDirectory(Path.GetDirectoryName(target)!);
            if (File.Exists(target) && File.ReadAllBytes(target).AsSpan().SequenceEqual(media.Data))
                continue;
            File.WriteAllBytes(target, media.Data);
        }
        File.WriteAllText(markdownPath, result.Markdown, new System.Text.UTF8Encoding(false));
    }

    private static MarkdownExportResult Convert(WordprocessingDocument doc, ConversionSettings settings)
    {
        var reader = new DocxReader(doc, settings);
        var model = reader.Read();
        string md = new MarkdownWriter(settings).Write(model);
        return new MarkdownExportResult { Markdown = md, Media = reader.Media };
    }
}
