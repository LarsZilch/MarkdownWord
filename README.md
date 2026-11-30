# MarkdownWord

A Markdown add-in for Microsoft Word (Windows). It works like Writage: you open `.md` files in Word, edit them as normal documents, and save them back as Markdown.

## Structure

| Folder | Contents |
|---|---|
| `src/MarkdownWord.Core` | Conversion engine (Markdig + OpenXML SDK), with no Word dependency |
| `src/MarkdownWord.Addin` | Word COM add-in (.NET Framework 4.8): ribbon tab *Markdown*, open/save, clipboard, styles, settings |
| `src/MarkdownWord.Cli` | `mdword` command line tool for testing and batch conversion |
| `tests/MarkdownWord.Core.Tests` | Round-trip, settings and Word document tests; `Corpus/*.md` must survive unchanged |
| `tools/install-addin.ps1` | Builds the add-in and installs it for the current user (no admin rights); `-Uninstall` removes it |
| `tools/addin-test.ps1` | Tests the installed add-in in a separate, invisible Word instance |
| `tools/word-roundtrip.ps1` | Integration check with real Word: md → docx → Word re-save + PDF → md |

## Status

- [x] Phase 1: Core engine. Covers CommonMark, GFM tables, footnotes, strikethrough, YAML frontmatter (style *Metadata*), code language (stored in a content control), images (`media/` folder) and every option in the Settings dialog.
- [x] Phase 2: COM add-in with a ribbon. Open/Save As Markdown (Ctrl+S then writes Markdown), automatic conversion of `.md` files opened with Word's own Open or a double-click, Paste/Copy Markdown, style buttons, Settings dialog, Welcome document, custom style set *MarkdownWord*.
- [ ] Phase 3: Math (LaTeX ⇄ OMML). Until then, math is kept verbatim in the *Raw Markdown* style.
- [ ] Phase 4: Citations
- [ ] Phase 5: Import Folder
- [ ] Phase 6: Text converter (native Open/Save dialogs)
- [ ] Phase 7: MSI installer

## Installation

Close Word, then run:

```bash
pwsh tools/install-addin.ps1
```

The *Markdown* tab appears the next time Word starts. Settings are stored in `%APPDATA%\MarkdownWord\settings.ini`. Errors are logged to `%LOCALAPPDATA%\MarkdownWord\addin.log`.

## Known differences

- When you open a `.md` file with Word's own Open or a double-click, Word may first show its *File Conversion* dialog (text encoding). Confirm it, and the add-in then replaces the plain text with the formatted document. *Markdown > Markdown öffnen* skips the dialog. Word's own Save As dialog does not offer `.md` until phase 6; use *Als Markdown speichern*.
- Files that are not valid UTF-8 are read in the Windows code page and saved as UTF-8.
- Markdown code blocks cannot contain images. Images placed in one are saved after the block.
- Word drops explicit left alignment of table columns. After a round trip through Word, `:---` comes back as `---`, which renders the same.
- Inside the italic *Block Quote* style, emphasis is set upright (`w:i="0"`).

```bash
dotnet test
dotnet run --project src/MarkdownWord.Cli -- md2docx in.md out.docx
```
