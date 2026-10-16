using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;

namespace MarkdownWord.Core.Tests;

internal static class TestUtil
{
    public const string TinyPngBase64 =
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII=";

    public static string CorpusDir => Path.Combine(AppContext.BaseDirectory, "Corpus");

    public static string Normalize(string s) => s.Replace("\r\n", "\n");

    public static MarkdownExportResult RoundTrip(string markdown, ConversionSettings? settings = null, string? baseDir = null)
    {
        settings ??= new ConversionSettings();
        var docx = MarkdownToDocx.Convert(markdown, new ImportOptions { BaseDirectory = baseDir, Settings = settings });
        using var ms = new MemoryStream(docx);
        return DocxToMarkdown.Convert(ms, settings);
    }

    public static string Md(string markdown, ConversionSettings? settings = null) =>
        RoundTrip(markdown, settings).Markdown;

    public static List<string> ValidationErrors(byte[] docx)
    {
        using var ms = new MemoryStream(docx);
        using var doc = WordprocessingDocument.Open(ms, false);
        var validator = new OpenXmlValidator(DocumentFormat.OpenXml.FileFormatVersions.Microsoft365);
        return validator.Validate(doc).Select(e => $"{e.Part?.Uri} {e.Path?.XPath}: {e.Description}").ToList();
    }
}
