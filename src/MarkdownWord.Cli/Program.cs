using MarkdownWord.Core;

// Command line front end for the conversion engine (testing and batch use).

if (args.Length < 2)
{
    Console.Error.WriteLine("""
        Usage:
          mdword md2docx <input.md> <output.docx>
          mdword docx2md <input.docx> <output.md> [options]
          mdword roundtrip <input.md> [options]      (prints md -> docx -> md)

        Options:
          --single-line   keep paragraphs on a single line (no wrap at 80)
          --tight         no empty lines between list items
          --compact       2-space indent
          --tildes        ~~~ code fences
          --html          preserve raw HTML
          --media <dir>   media folder name (default: media)
        """);
    return 2;
}

var settings = new ConversionSettings();
for (int i = 2; i < args.Length; i++)
{
    switch (args[i])
    {
        case "--single-line": settings.KeepParagraphOnSingleLine = true; break;
        case "--tight": settings.NoEmptyLinesBetweenListItems = true; break;
        case "--compact": settings.CompactIndent = true; break;
        case "--tildes": settings.CodeFence = CodeFenceStyle.Tildes; break;
        case "--html": settings.PreserveHtml = true; break;
        case "--media" when i + 1 < args.Length: settings.MediaFolder = args[++i]; break;
    }
}

try
{
    switch (args[0])
    {
        case "md2docx":
            MarkdownToDocx.ConvertFile(args[1], args[2], settings);
            break;
        case "docx2md":
            DocxToMarkdown.ConvertFile(args[1], args[2], settings);
            break;
        case "roundtrip":
        {
            var md = File.ReadAllText(args[1]);
            var docx = MarkdownToDocx.Convert(md, new ImportOptions
            {
                BaseDirectory = Path.GetDirectoryName(Path.GetFullPath(args[1])),
                Settings = settings,
            });
            using var ms = new MemoryStream(docx);
            Console.Out.Write(DocxToMarkdown.Convert(ms, settings).Markdown);
            break;
        }
        default:
            Console.Error.WriteLine($"Unknown command: {args[0]}");
            return 2;
    }
}
catch (Exception e) when (e is IOException or UnauthorizedAccessException or InvalidDataException)
{
    Console.Error.WriteLine(e.Message);
    return 1;
}
return 0;
