namespace MarkdownWord.Core.Tests;

public class SettingsTests
{
    private const string LongParagraph =
        "This paragraph is clearly longer than eighty characters so the writer has to decide whether to wrap it.\n";

    [Fact]
    public void Wraps_at_80_by_default()
    {
        var lines = TestUtil.Md(LongParagraph).TrimEnd('\n').Split('\n');
        Assert.True(lines.Length > 1);
        Assert.All(lines, l => Assert.True(l.Length <= 80, l));
    }

    [Fact]
    public void Single_line_paragraphs()
    {
        var s = new ConversionSettings { KeepParagraphOnSingleLine = true };
        Assert.Equal(LongParagraph, TestUtil.Md(LongParagraph, s));
    }

    [Fact]
    public void Tight_lists()
    {
        var s = new ConversionSettings { NoEmptyLinesBetweenListItems = true };
        Assert.Equal("- a\n- b\n    - c\n", TestUtil.Md("- a\n- b\n  - c\n", s));
    }

    [Fact]
    public void Compact_indent()
    {
        var s = new ConversionSettings { CompactIndent = true, NoEmptyLinesBetweenListItems = true };
        Assert.Equal("- a\n  - b\n", TestUtil.Md("- a\n    - b\n", s));
        // Ordered markers need at least their own width.
        Assert.Equal("1. a\n   - b\n", TestUtil.Md("1. a\n   - b\n", s));
    }

    [Fact]
    public void Tilde_fences()
    {
        var s = new ConversionSettings { CodeFence = CodeFenceStyle.Tildes };
        Assert.Equal("~~~js\nlet a = 1;\n~~~\n", TestUtil.Md("```js\nlet a = 1;\n```\n", s));
    }

    [Fact]
    public void Html_is_dropped_unless_preserved()
    {
        const string md = "<details>\n<summary>More</summary>\n</details>\n\nText with <kbd>Ctrl</kbd> key.\n";
        Assert.Equal("Text with Ctrl key.\n", TestUtil.Md(md));
        Assert.Equal(md, TestUtil.Md(md, new ConversionSettings { PreserveHtml = true }));
    }

    [Fact]
    public void Embedded_images_go_to_the_media_folder()
    {
        string dir = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "mdw-" + Guid.NewGuid().ToString("N"))).FullName;
        try
        {
            Directory.CreateDirectory(Path.Combine(dir, "img"));
            File.WriteAllBytes(Path.Combine(dir, "img", "dot.png"), Convert.FromBase64String(TestUtil.TinyPngBase64));

            // A path from the source document is kept.
            var r = TestUtil.RoundTrip("![A dot](img/dot.png)\n", baseDir: dir);
            Assert.Equal("![A dot](img/dot.png)\n", r.Markdown);
            Assert.Equal("img/dot.png", Assert.Single(r.Media).RelativePath);

            // Same image twice is stored once.
            r = TestUtil.RoundTrip("![a](img/dot.png) ![b](img/dot.png)\n", baseDir: dir);
            Assert.Single(r.Media);
        }
        finally
        {
            Directory.Delete(dir, true);
        }
    }

    [Fact]
    public void Images_without_source_path_get_media_names()
    {
        string md = "![x](data:image/png;base64," + TestUtil.TinyPngBase64 + ")\n";
        var r = TestUtil.RoundTrip(md, new ConversionSettings { MediaFolder = "assets" });
        Assert.Equal("![x](assets/image1.png)\n", r.Markdown);
        Assert.Equal("assets/image1.png", Assert.Single(r.Media).RelativePath);
    }
}
