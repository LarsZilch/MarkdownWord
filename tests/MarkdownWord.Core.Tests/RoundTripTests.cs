namespace MarkdownWord.Core.Tests;

public class RoundTripTests
{
    public static IEnumerable<object[]> CorpusFiles() =>
        Directory.GetFiles(TestUtil.CorpusDir, "*.md").Select(f => new object[] { Path.GetFileName(f) });

    [Theory]
    [MemberData(nameof(CorpusFiles))]
    public void Corpus_file_survives_round_trip_unchanged(string file)
    {
        string md = TestUtil.Normalize(File.ReadAllText(Path.Combine(TestUtil.CorpusDir, file)));
        Assert.Equal(md, TestUtil.Md(md));
    }

    [Theory]
    [MemberData(nameof(CorpusFiles))]
    public void Generated_docx_is_schema_valid(string file)
    {
        string md = File.ReadAllText(Path.Combine(TestUtil.CorpusDir, file));
        var docx = MarkdownToDocx.Convert(md, new ImportOptions { BaseDirectory = TestUtil.CorpusDir });
        var errors = TestUtil.ValidationErrors(docx);
        Assert.True(errors.Count == 0, string.Join("\n", errors));
    }

    [Theory]
    [InlineData("A *b* c\n")]
    [InlineData("***both***\n")]
    [InlineData("**bold *and italic***\n")]
    [InlineData("Price: 5 * 3 = 15\n")]
    [InlineData("snake_case_name and file_name.txt\n")]
    [InlineData("[not a link] and [@citation]\n")]
    [InlineData("A [link **bold**](http://x.org) here\n")]
    [InlineData("Use ``code with ` tick`` please\n")]
    [InlineData("C:\\Users\\path\n")]
    [InlineData("Tom & Jerry, \\&copy; and a & b\n")]
    [InlineData("a \\<div> tag and 1 < 2\n")]
    [InlineData("![alt text](missing.png \"title\")\n")]
    [InlineData("Math $E = mc^2$ inline\n")]
    [InlineData("$$\n\\int_0^1 x dx\n$$\n")]
    [InlineData("A ~ tilde and \\~\\~not strike\\~\\~\n")]
    [InlineData("> Quote with *emphasis* and **bold**\n")]
    public void Inline_constructs_round_trip(string md)
    {
        Assert.Equal(md, TestUtil.Md(md));
    }

    [Theory]
    [InlineData("\\# not a heading\n")]
    [InlineData("\\- not a list\n")]
    [InlineData("1\\. not a list\n")]
    [InlineData("\\> not a quote\n")]
    [InlineData("\\+ plus\n")]
    public void Block_markers_at_line_start_stay_escaped(string md)
    {
        Assert.Equal(md, TestUtil.Md(md));
    }

    [Fact]
    public void Wrapping_never_starts_a_line_with_a_block_marker()
    {
        string md = "Aaaaaaaaa bbbbbbbbb ccccccccc ddddddddd eeeeeeeee fffffffff ggggggggg hhhhhhhh - x and 1. y\n";
        string result = TestUtil.Md(md);
        foreach (var line in result.Split('\n').Skip(1))
        {
            Assert.False(line.StartsWith("- "), line);
            Assert.False(line.StartsWith("1. "), line);
        }
        Assert.Equal(Markdig.Markdown.ToHtml(md), Markdig.Markdown.ToHtml(result).Replace('\n', ' ').Replace("</p> ", "</p>\n"));
    }
}
