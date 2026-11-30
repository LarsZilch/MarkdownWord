using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using MarkdownWord.Core;
using Word = Microsoft.Office.Interop.Word;

namespace MarkdownWord.Addin
{
    /// <summary>
    /// The add-in's actions. Documents opened from (or saved as) Markdown are linked to their .md file:
    /// Word's own Save then writes Markdown instead of .docx.
    /// </summary>
    internal sealed class Commands : IDisposable
    {
        private const string Title = "MarkdownWord";

        /// <summary>Custom styles the Markdown mapping relies on (paragraph and character).</summary>
        private static readonly string[] CustomStyles =
        {
            "Code Block", "Inline Code", "Block Quote", "Metadata", "Horizontal Line", "HTML Block", "HTML Inline", "Raw Markdown",
        };

        private static readonly string[] MarkdownExtensions = { ".md", ".markdown", ".mdown", ".mkd", ".mdx" };

        private sealed class MarkdownLink
        {
            public MarkdownLink(string markdownPath)
            {
                MarkdownPath = markdownPath;
            }

            public string MarkdownPath { get; set; }
        }

        private readonly Word.Application _app;
        private readonly Word.ApplicationEvents4_Event _events;
        private readonly Dictionary<string, MarkdownLink> _links = new(StringComparer.OrdinalIgnoreCase);

        /// <summary>Plain text Markdown documents whose conversion failed; they stay as they are.</summary>
        private readonly HashSet<string> _notConvertible = new(StringComparer.OrdinalIgnoreCase);

        // A document must not be closed inside Word's DocumentOpen event, so conversion waits for the message loop.
        private readonly Timer _convertTimer = new() { Interval = 50 };

        public Commands(Word.Application app)
        {
            _app = app;
            _events = (Word.ApplicationEvents4_Event)app;
            _convertTimer.Tick += OnConvertTimer;
            _convertTimer.Start();   // a file Word was started with may already be open
            _events.DocumentOpen += OnDocumentOpen;
            _events.DocumentBeforeSave += OnDocumentBeforeSave;
            _events.DocumentBeforeClose += OnDocumentBeforeClose;
            CleanupTemp();
        }

        public void Dispose()
        {
            _convertTimer.Dispose();
            _events.DocumentOpen -= OnDocumentOpen;
            _events.DocumentBeforeSave -= OnDocumentBeforeSave;
            _events.DocumentBeforeClose -= OnDocumentBeforeClose;
        }

        private static string LocalFolder =>
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "MarkdownWord");

        private static string TempRoot => Path.Combine(Path.GetTempPath(), "MarkdownWord");

        public Word.Document ActiveDocument => _app.ActiveDocument;

        public IWin32Window? Owner
        {
            get
            {
                try
                {
                    return new Win32Window(new IntPtr(_app.ActiveWindow.Hwnd));
                }
                catch (COMException)
                {
                    return null;
                }
            }
        }

        // ------------------------------------------------------------ open / save

        public void OpenMarkdownInteractive()
        {
            using var dlg = new OpenFileDialog
            {
                Title = "Markdown öffnen",
                Filter = "Markdown (*.md;*.markdown;*.mdown;*.mkd;*.mdx)|*.md;*.markdown;*.mdown;*.mkd;*.mdx|Textdateien (*.txt)|*.txt|Alle Dateien (*.*)|*.*",
                Multiselect = true,
            };
            if (dlg.ShowDialog(Owner) != DialogResult.OK)
                return;
            foreach (var file in dlg.FileNames)
                OpenMarkdown(file);
        }

        public Word.Document OpenMarkdown(string path)
        {
            path = Path.GetFullPath(path);
            foreach (Word.Document open in _app.Documents)
            {
                if (LinkOf(open) is { } l && string.Equals(l.MarkdownPath, path, StringComparison.OrdinalIgnoreCase))
                {
                    open.Activate();
                    return open;
                }
            }

            string markdown = ReadMarkdown(path);
            string dir = Path.Combine(TempRoot, Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(dir);
            string docx = Path.Combine(dir, Path.GetFileNameWithoutExtension(path) + ".docx");
            using (var fs = File.Create(docx))
            {
                MarkdownToDocx.Convert(markdown, fs, new ImportOptions
                {
                    BaseDirectory = Path.GetDirectoryName(path),
                    Settings = SettingsStore.Load(),
                });
            }

            Word.Document doc = _app.Documents.Open(FileName: docx, AddToRecentFiles: false);
            ApplyCustomStyleSet(doc);
            _links[doc.FullName] = new MarkdownLink(path);
            doc.Saved = true;
            UpdateCaption(doc);
            return doc;
        }

        private static string ReadMarkdown(string path)
        {
            byte[] bytes;
            // Word may still have the file open for writing.
            using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            using (var ms = new MemoryStream())
            {
                fs.CopyTo(ms);
                bytes = ms.ToArray();
            }
            try
            {
                using var reader = new StreamReader(new MemoryStream(bytes), new UTF8Encoding(false, throwOnInvalidBytes: true));
                return reader.ReadToEnd();
            }
            catch (DecoderFallbackException)
            {
                // Not UTF-8: older file in the Windows code page.
                return Encoding.Default.GetString(bytes);
            }
        }

        private void OnDocumentOpen(Word.Document doc)
        {
            try
            {
                _notConvertible.Remove(doc.FullName);
                _convertTimer.Start();
            }
            catch (Exception e)
            {
                Log.Error(nameof(OnDocumentOpen), e);
            }
        }

        /// <summary>Replaces Markdown files Word opened itself (as plain text) with their formatted version.</summary>
        private void OnConvertTimer(object? sender, EventArgs e)
        {
            _convertTimer.Stop();
            try
            {
                foreach (var doc in _app.Documents.Cast<Word.Document>().Where(IsPlainTextMarkdown).ToList())
                    ConvertPlainText(doc);
            }
            catch (Exception ex)
            {
                Log.Error(nameof(OnConvertTimer), ex);
            }
        }

        private bool IsPlainTextMarkdown(Word.Document doc) =>
            MarkdownExtensions.Contains(Path.GetExtension(doc.FullName), StringComparer.OrdinalIgnoreCase)
            && doc.SaveFormat is (int)Word.WdSaveFormat.wdFormatText or (int)Word.WdSaveFormat.wdFormatEncodedText
            && doc.Saved
            && File.Exists(doc.FullName)
            && !_notConvertible.Contains(doc.FullName);

        private void ConvertPlainText(Word.Document doc)
        {
            string path = doc.FullName;
            try
            {
                var converted = OpenMarkdown(path);
                doc.Close(Word.WdSaveOptions.wdDoNotSaveChanges);
                converted.Activate();
            }
            catch (Exception e)
            {
                _notConvertible.Add(path);
                Log.Error(nameof(ConvertPlainText), e);
                ShowError(e);
            }
        }

        public void SaveAsMarkdownInteractive()
        {
            var doc = ActiveDocument;
            var link = LinkOf(doc);
            string initialDir = link != null ? Path.GetDirectoryName(link.MarkdownPath)! : doc.Path;
            string name = link != null ? Path.GetFileName(link.MarkdownPath) : Path.GetFileNameWithoutExtension(doc.Name) + ".md";

            using var dlg = new SaveFileDialog
            {
                Title = "Als Markdown speichern",
                Filter = "Markdown (*.md)|*.md|Alle Dateien (*.*)|*.*",
                DefaultExt = "md",
                FileName = name,
                OverwritePrompt = true,
            };
            if (!string.IsNullOrEmpty(initialDir) && Directory.Exists(initialDir))
                dlg.InitialDirectory = initialDir;
            if (dlg.ShowDialog(Owner) != DialogResult.OK)
                return;
            SaveAsMarkdown(doc, dlg.FileName);
        }

        /// <summary>
        /// Writes the document as Markdown. Markdown documents and new documents are linked to that file
        /// from now on. An existing Word file only gets a Markdown copy: Save must keep writing the Word file.
        /// </summary>
        public void SaveAsMarkdown(Word.Document doc, string path)
        {
            path = Path.GetFullPath(path);
            WriteMarkdown(doc, path);
            var link = LinkOf(doc);
            if (link == null && !string.IsNullOrEmpty(doc.Path))
                return;
            if (link != null)
                link.MarkdownPath = path;
            else
                _links[doc.FullName] = new MarkdownLink(path);
            doc.Saved = true;
            UpdateCaption(doc);
        }

        public string ToMarkdown(Word.Document doc) =>
            DocxToMarkdown.ConvertFlatOpc(doc.WordOpenXML, SettingsStore.Load()).Markdown;

        private static void WriteMarkdown(Word.Document doc, string path)
        {
            var result = DocxToMarkdown.ConvertFlatOpc(doc.WordOpenXML, SettingsStore.Load());
            DocxToMarkdown.WriteResult(result, path);
        }

        private MarkdownLink? LinkOf(Word.Document doc)
        {
            try
            {
                return _links.TryGetValue(doc.FullName, out var link) ? link : null;
            }
            catch (COMException)
            {
                return null;
            }
        }

        public string? MarkdownPathOf(Word.Document doc) => LinkOf(doc)?.MarkdownPath;

        private void UpdateCaption(Word.Document doc)
        {
            if (LinkOf(doc) is not { } link)
                return;
            try
            {
                foreach (Word.Window w in doc.Windows)
                    w.Caption = Path.GetFileName(link.MarkdownPath);
            }
            catch (COMException)
            {
            }
        }

        private void OnDocumentBeforeSave(Word.Document doc, ref bool saveAsUI, ref bool cancel)
        {
            // "Save as" goes through Word's dialog (e.g. to keep a .docx copy); plain "Save" writes Markdown.
            var link = LinkOf(doc);
            if (link == null || saveAsUI)
                return;
            cancel = true;
            try
            {
                WriteMarkdown(doc, link.MarkdownPath);
                doc.Saved = true;
                UpdateCaption(doc);
            }
            catch (Exception e)
            {
                ShowError(e);
            }
        }

        private void OnDocumentBeforeClose(Word.Document doc, ref bool cancel)
        {
            var link = LinkOf(doc);
            if (link == null)
                return;
            if (!doc.Saved)
            {
                var answer = MessageBox.Show(Owner,
                    $"Möchten Sie die Änderungen an \"{Path.GetFileName(link.MarkdownPath)}\" speichern?",
                    Title, MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);
                if (answer == DialogResult.Cancel)
                {
                    cancel = true;
                    return;
                }
                if (answer == DialogResult.Yes)
                {
                    try
                    {
                        WriteMarkdown(doc, link.MarkdownPath);
                    }
                    catch (Exception e)
                    {
                        ShowError(e);
                        cancel = true;
                        return;
                    }
                }
                // Word must not ask again for the temporary .docx.
                doc.Saved = true;
            }
            _links.Remove(doc.FullName);
        }

        private static void ApplyCustomStyleSet(Word.Document doc)
        {
            // A Word style set named "MarkdownWord" (Design > Style Sets > Save as New Style Set)
            // replaces the default look of documents opened from Markdown.
            string set = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                "Microsoft", "QuickStyles", "MarkdownWord.dotx");
            if (!File.Exists(set))
                return;
            try
            {
                object name = "MarkdownWord";
                doc.ApplyQuickStyleSet2(ref name);
            }
            catch (COMException)
            {
            }
        }

        private static void CleanupTemp()
        {
            try
            {
                if (!Directory.Exists(TempRoot))
                    return;
                foreach (var dir in Directory.GetDirectories(TempRoot))
                {
                    try
                    {
                        if (Directory.GetLastWriteTimeUtc(dir) < DateTime.UtcNow.AddDays(-1))
                            Directory.Delete(dir, true);
                    }
                    catch (IOException)
                    {
                    }
                    catch (UnauthorizedAccessException)
                    {
                    }
                }
            }
            catch (IOException)
            {
            }
        }

        // ------------------------------------------------------------ clipboard

        public void PasteMarkdownFromClipboard()
        {
            string text = Clipboard.ContainsText() ? Clipboard.GetText(TextDataFormat.UnicodeText) : string.Empty;
            if (string.IsNullOrWhiteSpace(text))
            {
                MessageBox.Show(Owner, "Die Zwischenablage enthält keinen Text.", Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            PasteMarkdown(text);
        }

        public void PasteMarkdown(string markdown)
        {
            var doc = ActiveDocument;
            string? baseDir = LinkOf(doc) is { } link ? Path.GetDirectoryName(link.MarkdownPath)
                : string.IsNullOrEmpty(doc.Path) ? null : doc.Path;
            string xml = MarkdownToDocx.ConvertToFlatOpc(markdown, new ImportOptions
            {
                BaseDirectory = baseDir,
                Settings = SettingsStore.Load(),
            });

            // Like a normal paste: replace the selection, leave the cursor after the inserted content.
            var sel = _app.Selection;
            int start = sel.Start;
            int lengthBefore = doc.Content.End - (sel.End - sel.Start);
            sel.Range.InsertXML(xml);
            int end = start + (doc.Content.End - lengthBefore);
            sel.SetRange(end, end);
        }

        public void CopyMarkdownToClipboard()
        {
            string? md = SelectionToMarkdown();
            if (md == null)
            {
                MessageBox.Show(Owner, "Bitte zuerst Text markieren.", Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            Clipboard.SetText(md, TextDataFormat.UnicodeText);
        }

        public string? SelectionToMarkdown()
        {
            var range = _app.Selection.Range;
            if (range.Start == range.End)
                return null;
            return DocxToMarkdown.ConvertFlatOpc(range.WordOpenXML, SettingsStore.Load()).Markdown;
        }

        // ------------------------------------------------------------ formatting

        public void ApplyBlockStyle(string tag)
        {
            object style;
            switch (tag)
            {
                case "normal": style = Word.WdBuiltinStyle.wdStyleNormal; break;
                case "h1": style = Word.WdBuiltinStyle.wdStyleHeading1; break;
                case "h2": style = Word.WdBuiltinStyle.wdStyleHeading2; break;
                case "h3": style = Word.WdBuiltinStyle.wdStyleHeading3; break;
                case "h4": style = Word.WdBuiltinStyle.wdStyleHeading4; break;
                case "h5": style = Word.WdBuiltinStyle.wdStyleHeading5; break;
                case "h6": style = Word.WdBuiltinStyle.wdStyleHeading6; break;
                case "code": style = "Code Block"; break;
                case "quote": style = "Block Quote"; break;
                case "meta": style = "Metadata"; break;
                default: return;
            }
            if (style is string)
                EnsureStyles(ActiveDocument);
            _app.Selection.Paragraphs.set_Style(ref style);
        }

        public void ToggleInlineCode()
        {
            var range = _app.Selection.Range;
            if (range.Start == range.End)
                return;
            EnsureStyles(ActiveDocument);

            bool isCode = false;
            try
            {
                isCode = range.CharacterStyle is Word.Style s && s.NameLocal == "Inline Code";
            }
            catch (COMException)
            {
            }
            object style = isCode ? Word.WdBuiltinStyle.wdStyleDefaultParagraphFont : "Inline Code";
            range.set_Style(ref style);
        }

        public void InsertLink()
        {
            _app.Dialogs[Word.WdWordDialog.wdDialogInsertHyperlink].Show();
        }

        public void InsertHorizontalLine()
        {
            var doc = ActiveDocument;
            EnsureStyles(doc);
            object rule = "Horizontal Line";
            object normal = Word.WdBuiltinStyle.wdStyleNormal;

            // Work like a user would: go to the end of the paragraph and press Enter.
            var sel = _app.Selection;
            var para = sel.Paragraphs.First;
            string text = para.Range.Text.TrimEnd('\r', '\a', ' ');
            int end = para.Range.End - 1;
            sel.SetRange(end, end);
            if (text.Length > 0)
                sel.TypeParagraph();
            sel.Paragraphs.First.set_Style(ref rule);
            sel.TypeParagraph();
            sel.Paragraphs.First.set_Style(ref normal);
        }

        /// <summary>Copies the Markdown styles into documents that were not created from Markdown.</summary>
        private void EnsureStyles(Word.Document doc)
        {
            var missing = new List<string>();
            foreach (var name in CustomStyles)
            {
                if (!HasStyle(doc, name))
                    missing.Add(name);
            }
            if (missing.Count == 0)
                return;

            string template = Path.Combine(LocalFolder, "MarkdownWord-Styles.docx");
            Directory.CreateDirectory(LocalFolder);
            File.WriteAllBytes(template, MarkdownToDocx.Convert(string.Empty));

            foreach (var name in missing)
            {
                _app.OrganizerCopy(template, doc.FullName, name, Word.WdOrganizerObject.wdOrganizerObjectStyles);
            }
        }

        private static bool HasStyle(Word.Document doc, string name)
        {
            try
            {
                object key = name;
                return doc.Styles[ref key] != null;
            }
            catch (COMException)
            {
                return false;
            }
        }

        // ------------------------------------------------------------ misc

        public void OpenWelcome()
        {
            Directory.CreateDirectory(LocalFolder);
            string path = Path.Combine(LocalFolder, "Willkommen.md");
            using (var res = typeof(Commands).Assembly.GetManifestResourceStream("MarkdownWord.Willkommen.md")!)
            using (var fs = File.Create(path))
                res.CopyTo(fs);
            OpenMarkdown(path);
        }

        public void ShowSettings()
        {
            using var form = new SettingsForm(SettingsStore.Load());
            if (form.ShowDialog(Owner) == DialogResult.OK)
                SettingsStore.Save(form.Result);
        }

        public void ShowError(Exception e)
        {
            MessageBox.Show(Owner, e.Message, Title, MessageBoxButtons.OK, MessageBoxIcon.Error);
        }

        private sealed class Win32Window : IWin32Window
        {
            public Win32Window(IntPtr handle)
            {
                Handle = handle;
            }

            public IntPtr Handle { get; }
        }
    }
}
