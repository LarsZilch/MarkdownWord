using System;
using System.Drawing;
using System.Windows.Forms;
using MarkdownWord.Core;

namespace MarkdownWord.Addin
{
    /// <summary>The Settings dialog (options for the Markdown output).</summary>
    internal sealed class SettingsForm : Form
    {
        private readonly CheckBox _singleLine = new() { Text = "Absätze in einer Zeile belassen (kein Umbruch nach 80 Zeichen)", AutoSize = true };
        private readonly CheckBox _tight = new() { Text = "Keine Leerzeilen zwischen Listeneinträgen", AutoSize = true };
        private readonly RadioButton _indent4 = new() { Text = "Standard (4 Leerzeichen)", AutoSize = true };
        private readonly RadioButton _indent2 = new() { Text = "Kompakt (2 Leerzeichen)", AutoSize = true };
        private readonly CheckBox _tildes = new() { Text = "Codeblöcke mit Tilden (~~~) statt Backticks (```)", AutoSize = true };
        private readonly CheckBox _html = new() { Text = "HTML beibehalten (z. B. <details>, <div>, <kbd>)", AutoSize = true };
        private readonly TextBox _media = new() { Width = 220 };

        public SettingsForm(ConversionSettings settings)
        {
            Text = "MarkdownWord – Einstellungen";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterParent;
            AutoSize = true;
            AutoSizeMode = AutoSizeMode.GrowAndShrink;
            Font = SystemFonts.MessageBoxFont;
            Padding = new Padding(12);

            _singleLine.Checked = settings.KeepParagraphOnSingleLine;
            _tight.Checked = settings.NoEmptyLinesBetweenListItems;
            _indent2.Checked = settings.CompactIndent;
            _indent4.Checked = !settings.CompactIndent;
            _tildes.Checked = settings.CodeFence == CodeFenceStyle.Tildes;
            _html.Checked = settings.PreserveHtml;
            _media.Text = settings.MediaFolder;
            Result = settings.Clone();

            var layout = new TableLayoutPanel { ColumnCount = 1, AutoSize = true, Dock = DockStyle.Fill };
            layout.Controls.Add(Section("Absatz", _singleLine));
            layout.Controls.Add(Section("Listen", _tight));
            layout.Controls.Add(Section("Einrückung (verschachtelte Listen, Folgeabsätze)", _indent4, _indent2));
            layout.Controls.Add(Section("Codeblöcke", _tildes));
            layout.Controls.Add(Section("HTML", _html));

            var mediaRow = new FlowLayoutPanel { AutoSize = true, WrapContents = false };
            mediaRow.Controls.Add(new Label { Text = "Ordner für Bilder (relativ zur .md-Datei):", AutoSize = true, Margin = new Padding(0, 6, 6, 0) });
            mediaRow.Controls.Add(_media);
            layout.Controls.Add(Section("Media", mediaRow));

            var ok = new Button { Text = "OK", DialogResult = DialogResult.OK, AutoSize = true, MinimumSize = new Size(88, 0) };
            var cancel = new Button { Text = "Abbrechen", DialogResult = DialogResult.Cancel, AutoSize = true, MinimumSize = new Size(88, 0) };
            var buttons = new FlowLayoutPanel { FlowDirection = FlowDirection.RightToLeft, AutoSize = true, Dock = DockStyle.Fill, Margin = new Padding(0, 8, 0, 0) };
            buttons.Controls.Add(cancel);
            buttons.Controls.Add(ok);
            layout.Controls.Add(buttons);

            Controls.Add(layout);
            AcceptButton = ok;
            CancelButton = cancel;
            ok.Click += OnOk;
        }

        public ConversionSettings Result { get; private set; }

        private static GroupBox Section(string title, params Control[] controls)
        {
            var box = new GroupBox { Text = title, AutoSize = true, Dock = DockStyle.Fill, Padding = new Padding(8, 4, 8, 6) };
            var flow = new FlowLayoutPanel { FlowDirection = FlowDirection.TopDown, AutoSize = true, Dock = DockStyle.Fill, WrapContents = false };
            flow.Controls.AddRange(controls);
            box.Controls.Add(flow);
            return box;
        }

        private void OnOk(object? sender, EventArgs e)
        {
            string media = _media.Text.Trim().Trim('/', '\\');
            if (media.IndexOfAny(System.IO.Path.GetInvalidPathChars()) >= 0 || media.Contains(".."))
            {
                MessageBox.Show(this, "Der Ordnername ist ungültig.", Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                DialogResult = DialogResult.None;
                return;
            }

            Result = new ConversionSettings
            {
                KeepParagraphOnSingleLine = _singleLine.Checked,
                NoEmptyLinesBetweenListItems = _tight.Checked,
                CompactIndent = _indent2.Checked,
                CodeFence = _tildes.Checked ? CodeFenceStyle.Tildes : CodeFenceStyle.Backticks,
                PreserveHtml = _html.Checked,
                MediaFolder = media.Length == 0 ? "media" : media,
            };
        }
    }
}
