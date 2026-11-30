using DocumentFormat.OpenXml.Packaging;
using MarkdownWord.Core.Import;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;

namespace MarkdownWord.Core.Tests;

/// <summary>Markdown and Word files from unknown sources must not reach other computers or folders. No test uses the network.</summary>
public class SecurityTests
{
    private const string Base = @"C:\docs";

    [Theory]
    [InlineData("//server.invalid/share/a.png")]
    [InlineData(@"\\server.invalid\share\a.png")]
    [InlineData(@"\\server.invalid\share\LONGNA~1.png")]
    [InlineData("file://server.invalid/share/a.png")]
    [InlineData("file:////server.invalid/share/a.png")]
    [InlineData("%5C%5Cserver.invalid%5Cshare%5Ca.png")]
    [InlineData("%2F%2Fserver.invalid/share/a.png")]
    [InlineData("/%5Cserver.invalid/share/a.png")]
    [InlineData(@"\\?\UNC\server.invalid\share\a.png")]
    [InlineData("%5C%5C.%5CUNC%5Cserver.invalid%5Cshare%5Ca.png")]
    [InlineData("%5C%3F%3F%5CUNC%5Cserver.invalid%5Cshare%5Ca.png")]
    public void Network_and_device_image_paths_are_not_resolved(string url)
    {
        Assert.Null(DocxBuilder.ResolveImagePath(url, Base));
        Assert.Null(DocxBuilder.ResolveImagePath(url, null));
    }

    [Theory]
    [InlineData("img/a%20b.png", Base, @"C:\docs\img\a b.png")]
    [InlineData("../a.png", Base, @"C:\a.png")]
    [InlineData(@"C:\pics\a.png", Base, @"C:\pics\a.png")]
    [InlineData("file:///C:/pics/a.png", null, @"C:\pics\a.png")]
    [InlineData("img/a.png", @"\\server.invalid\share\docs", @"\\server.invalid\share\docs\img\a.png")]
    [InlineData("../../../../other.invalid/x/a.png", @"\\server.invalid\share\docs", @"\\server.invalid\share\other.invalid\x\a.png")]
    public void Other_image_paths_still_work(string url, string? baseDirectory, string expected)
    {
        string? path = DocxBuilder.ResolveImagePath(url, baseDirectory);
        Assert.NotNull(path);
        Assert.Equal(expected, Path.GetFullPath(path!));
    }

    [Fact]
    public void Image_with_a_device_path_is_not_loaded()
    {
        // Exists locally, but is written like a network path (\\...).
        using var temp = new TempFolder();
        string file = Path.Combine(temp.Path, "a.png");
        File.WriteAllBytes(file, Convert.FromBase64String(TestUtil.TinyPngBase64));
        string md = "![x](" + Uri.EscapeDataString(@"\\?\" + file) + ")\n";

        var result = TestUtil.RoundTrip(md, baseDir: temp.Path);

        Assert.Empty(result.Media);
        Assert.Equal(md, result.Markdown);
    }

    [Theory]
    [InlineData("%2e%2e/docs-x/image.png")]
    [InlineData("..%5Cdocs-x%5Cimage.png")]
    [InlineData("%5C%5Cserver.invalid%5Cshare%5CLONGNA~1.png")]
    [InlineData("%2Fimage.png")]
    [InlineData("C%3A%5Cimage.png")]
    [InlineData("notes.md%3Aimage.png")]
    [InlineData("image%3F.png")]
    public void Unsafe_encoded_picture_names_are_replaced(string name)
    {
        byte[] docx = MarkdownToDocx.Convert("![x](data:image/png;base64," + TestUtil.TinyPngBase64 + ")\n");
        using var ms = new MemoryStream();
        ms.Write(docx, 0, docx.Length);
        using (var doc = WordprocessingDocument.Open(ms, true))
            doc.MainDocumentPart!.Document!.Descendants<DW.DocProperties>().Single().Name = name;
        ms.Position = 0;

        var result = DocxToMarkdown.Convert(ms);

        Assert.Equal("media/image1.png", Assert.Single(result.Media).RelativePath);
        Assert.Equal("![x](media/image1.png)\n", result.Markdown);
    }

    [Fact]
    public void Media_is_never_written_to_a_sibling_folder_with_the_same_prefix()
    {
        using var temp = new TempFolder();
        string docs = Directory.CreateDirectory(Path.Combine(temp.Path, "docs")).FullName;
        string victim = Path.Combine(Directory.CreateDirectory(Path.Combine(temp.Path, "docs-x")).FullName, "image.png");
        File.WriteAllText(victim, "original");

        DocxToMarkdown.WriteResult(
            new MarkdownExportResult
            {
                Markdown = "x\n",
                Media = new[] { new MediaFile("../docs-x/image.png", new byte[] { 1 }), new MediaFile("media/ok.png", new byte[] { 2 }) },
            },
            Path.Combine(docs, "a.md"));

        Assert.Equal("original", File.ReadAllText(victim));
        Assert.True(File.Exists(Path.Combine(docs, "media", "ok.png")));
    }

    private sealed class TempFolder : IDisposable
    {
        public string Path { get; } = Directory.CreateDirectory(
            System.IO.Path.Combine(System.IO.Path.GetTempPath(), "mdw-" + Guid.NewGuid().ToString("N"))).FullName;

        public void Dispose() => Directory.Delete(Path, true);
    }
}
