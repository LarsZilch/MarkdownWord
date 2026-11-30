using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace MarkdownWord.Core.Tests;

/// <summary>Documents shaped like the ones Word itself writes (localized style ids, fields, direct formatting).</summary>
public class WordDocumentTests
{
    private static string Convert(Action<Body> build, Action<Numbering>? numbering = null)
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.AddNewPart<StyleDefinitionsPart>().Styles = new Styles(
                new Style(new StyleName { Val = "Normal" }) { Type = StyleValues.Paragraph, StyleId = "Standard", Default = true },
                new Style(new StyleName { Val = "heading 1" }, new BasedOn { Val = "Standard" },
                    new StyleParagraphProperties(new OutlineLevel { Val = 0 })) { Type = StyleValues.Paragraph, StyleId = "berschrift1" },
                new Style(new StyleName { Val = "heading 2" }, new BasedOn { Val = "Standard" },
                    new StyleParagraphProperties(new OutlineLevel { Val = 1 })) { Type = StyleValues.Paragraph, StyleId = "berschrift2" },
                new Style(new StyleName { Val = "Strong" }, new StyleRunProperties(new Bold())) { Type = StyleValues.Character, StyleId = "Fett" },
                new Style(new StyleName { Val = "Quote" }, new BasedOn { Val = "Standard" },
                    new StyleParagraphProperties(new Indentation { Left = "864" })) { Type = StyleValues.Paragraph, StyleId = "Zitat" },
                new Style(new StyleName { Val = "List Paragraph" }, new BasedOn { Val = "Standard" },
                    new StyleParagraphProperties(new Indentation { Left = "720" })) { Type = StyleValues.Paragraph, StyleId = "Listenabsatz" });
            if (numbering != null)
            {
                var n = new Numbering();
                numbering(n);
                main.AddNewPart<NumberingDefinitionsPart>().Numbering = n;
            }
            var body = new Body();
            build(body);
            main.Document = new Document(body);
        }
        ms.Position = 0;
        return DocxToMarkdown.Convert(ms).Markdown;
    }

    private static Paragraph P(string? style, params OpenXmlElement[] content)
    {
        var p = new Paragraph();
        if (style != null)
            p.Append(new ParagraphProperties(new ParagraphStyleId { Val = style }));
        p.Append(content);
        return p;
    }

    private static Run R(string text, params OpenXmlElement[] props) =>
        new(new RunProperties(props), new Text(text) { Space = SpaceProcessingModeValues.Preserve });

    [Fact]
    public void Localized_heading_styles_are_recognized_by_name()
    {
        string md = Convert(b =>
        {
            b.Append(P("berschrift1", R("Titel")));
            b.Append(P("berschrift2", R("Unter")));
            b.Append(P(null, R("Text")));
        });
        Assert.Equal("# Titel\n\n## Unter\n\nText\n", md);
    }

    [Fact]
    public void Direct_and_style_formatting()
    {
        string md = Convert(b => b.Append(P(null,
            R("plain "),
            R("bold", new Bold()),
            R(" and "),
            new Run(new RunProperties(new RunStyle { Val = "Fett" }), new Text("strong")),
            R(" "),
            R("off", new Bold { Val = false }),
            R(" "),
            R("code", new RunFonts { Ascii = "Courier New" }))));
        Assert.Equal("plain **bold** and **strong** off `code`\n", md);
    }

    [Fact]
    public void Bold_runs_with_trailing_space_produce_valid_emphasis()
    {
        string md = Convert(b => b.Append(P(null, R("Hello ", new Bold()), R("world"))));
        Assert.Equal("**Hello** world\n", md);
    }

    [Fact]
    public void Complex_hyperlink_field()
    {
        string md = Convert(b => b.Append(P(null,
            R("See "),
            new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
            new Run(new FieldCode(" HYPERLINK \"https://example.org/\" \\o \"tip\" ") { Space = SpaceProcessingModeValues.Preserve }),
            new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
            R("the site"),
            new Run(new FieldChar { FieldCharType = FieldCharValues.End }),
            R("."))));
        Assert.Equal("See [the site](https://example.org/).\n", md);
    }

    [Fact]
    public void Word_numbering_becomes_markdown_lists()
    {
        string md = Convert(
            b =>
            {
                Paragraph Item(string text, int numId, int lvl) => new(
                    new ParagraphProperties(new ParagraphStyleId { Val = "Listenabsatz" },
                        new NumberingProperties(new NumberingLevelReference { Val = lvl }, new NumberingId { Val = numId })),
                    R(text));
                b.Append(Item("eins", 1, 0));
                b.Append(Item("zwei", 1, 0));
                b.Append(Item("unter", 1, 1));
                b.Append(P("Listenabsatz", R("weiter")));
                b.Append(P(null, R("Ende")));
                b.Append(Item("drei", 2, 0));
            },
            n =>
            {
                n.Append(new AbstractNum(
                    new Level(new StartNumberingValue { Val = 1 }, new NumberingFormat { Val = NumberFormatValues.Decimal }, new LevelText { Val = "%1." },
                        new PreviousParagraphProperties(new Indentation { Left = "720", Hanging = "360" })) { LevelIndex = 0 },
                    new Level(new NumberingFormat { Val = NumberFormatValues.Bullet }, new LevelText { Val = "o" },
                        new PreviousParagraphProperties(new Indentation { Left = "1440", Hanging = "360" })) { LevelIndex = 1 })
                { AbstractNumberId = 0 });
                n.Append(new NumberingInstance(new AbstractNumId { Val = 0 }) { NumberID = 1 });
                n.Append(new NumberingInstance(new AbstractNumId { Val = 0 }) { NumberID = 2 });
            });
        Assert.Equal("1. eins\n\n2. zwei\n\n    - unter\n\n    weiter\n\nEnde\n\n1. drei\n", md);
    }

    [Fact]
    public void Continued_numbering_keeps_the_number()
    {
        string md = Convert(
            b =>
            {
                Paragraph Item(string text) => new(
                    new ParagraphProperties(new NumberingProperties(new NumberingLevelReference { Val = 0 }, new NumberingId { Val = 1 })),
                    R(text));
                b.Append(Item("a"));
                b.Append(Item("b"));
                b.Append(P(null, R("interrupt")));
                b.Append(Item("c"));
            },
            n =>
            {
                n.Append(new AbstractNum(
                    new Level(new StartNumberingValue { Val = 1 }, new NumberingFormat { Val = NumberFormatValues.Decimal }, new LevelText { Val = "%1." }) { LevelIndex = 0 })
                { AbstractNumberId = 0 });
                n.Append(new NumberingInstance(new AbstractNumId { Val = 0 }) { NumberID = 1 });
            });
        Assert.Equal("1. a\n\n2. b\n\ninterrupt\n\n3. c\n", md);
    }

    [Fact]
    public void Quote_style_and_tracked_changes()
    {
        string md = Convert(b =>
        {
            b.Append(P("Zitat", R("zitiert")));
            b.Append(new Paragraph(
                R("keep "),
                new InsertedRun(R("inserted")) { Author = "x", Id = "1" },
                new DeletedRun(new Run(new DeletedText("deleted"))) { Author = "x", Id = "2" }));
        });
        Assert.Equal("> zitiert\n\nkeep inserted\n", md);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Image_in_a_code_block_is_kept_after_the_block(bool sameParagraphAsCode)
    {
        byte[] docx = MarkdownToDocx.Convert(
            "```csharp\nvar x = 1;\nvar y = 2;\n```\n\n![x](data:image/png;base64," + TestUtil.TinyPngBase64 + ")\n\nEnd\n");
        using var ms = new MemoryStream();
        ms.Write(docx, 0, docx.Length);
        using (var doc = WordprocessingDocument.Open(ms, true))
        {
            var body = doc.MainDocumentPart!.Document!.Body!;
            var imageRun = (Run)body.Descendants<Drawing>().Single().Parent!;
            var imageParagraph = (Paragraph)imageRun.Parent!;
            var firstLine = body.Descendants<Paragraph>().First(p => p.InnerText.Contains("var x"));
            imageRun.Remove();
            imageParagraph.Remove();
            if (sameParagraphAsCode)
            {
                firstLine.Append(imageRun);
            }
            else
            {
                var codeParagraph = new Paragraph(imageRun);
                codeParagraph.PrependChild((ParagraphProperties)firstLine.ParagraphProperties!.CloneNode(true));
                firstLine.InsertAfterSelf(codeParagraph);
            }
        }
        ms.Position = 0;

        var result = DocxToMarkdown.Convert(ms);

        Assert.Equal("```csharp\nvar x = 1;\nvar y = 2;\n```\n\n![x](media/image1.png)\n\nEnd\n", result.Markdown);
        Assert.Equal("media/image1.png", Assert.Single(result.Media).RelativePath);
    }
}
