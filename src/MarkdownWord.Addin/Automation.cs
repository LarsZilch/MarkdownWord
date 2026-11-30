using System.Reflection;
using System.Runtime.InteropServices;

namespace MarkdownWord.Addin
{
    /// <summary>
    /// Scriptable surface: Application.COMAddIns("MarkdownWord.Connect").Object.
    /// Used by the integration test script; runs the same code as the ribbon without dialogs.
    /// </summary>
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    public sealed class Automation
    {
        private readonly Connect _connect;

        internal Automation(Connect connect)
        {
            _connect = connect;
        }

        public bool IsRibbonLoaded() => _connect.RibbonLoaded;

        public void ActivateTab() => _connect.ActivateTab();

        public string GetVersion() => typeof(Automation).Assembly.GetName().Version!.ToString();

        public string GetRibbonXml() => _connect.GetCustomUI("Microsoft.Word.Document");

        public void OpenMarkdown(string path) => _connect.Commands.OpenMarkdown(path);

        public void SaveAsMarkdown(string path) => _connect.Commands.SaveAsMarkdown(_connect.Commands.ActiveDocument, path);

        public string MarkdownPath() => _connect.Commands.MarkdownPathOf(_connect.Commands.ActiveDocument) ?? string.Empty;

        public string DocumentMarkdown() => _connect.Commands.ToMarkdown(_connect.Commands.ActiveDocument);

        public string SelectionMarkdown() => _connect.Commands.SelectionToMarkdown() ?? string.Empty;

        public void PasteMarkdown(string markdown) => _connect.Commands.PasteMarkdown(markdown);

        public void ApplyBlockStyle(string tag) => _connect.Commands.ApplyBlockStyle(tag);

        public void ToggleInlineCode() => _connect.Commands.ToggleInlineCode();

        public void InsertHorizontalLine() => _connect.Commands.InsertHorizontalLine();
    }
}
