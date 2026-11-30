using System;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using Word = Microsoft.Office.Interop.Word;

namespace MarkdownWord.Addin
{
    /// <summary>COM entry point Word loads (ProgID MarkdownWord.Connect).</summary>
    [ComVisible(true)]
    [Guid(ClassId)]
    [ProgId(ProgIdName)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    public class Connect : IDTExtensibility2, IRibbonExtensibility
    {
        public const string ClassId = "65183615-370A-4473-8A95-07DB4F9AC26E";
        public const string ProgIdName = "MarkdownWord.Connect";

        private Word.Application? _app;
        private Commands? _commands;
        private IRibbonUI? _ribbon;

        internal void ActivateTab() => _ribbon?.ActivateTab("mdwTab");

        static Connect()
        {
            // WINWORD.EXE has no binding redirects for our dependencies: load them from our folder.
            AppDomain.CurrentDomain.AssemblyResolve += (_, e) =>
            {
                string dir = Path.GetDirectoryName(typeof(Connect).Assembly.Location)!;
                string file = Path.Combine(dir, new AssemblyName(e.Name).Name + ".dll");
                return File.Exists(file) ? Assembly.LoadFrom(file) : null;
            };
            Log.Write("loaded into " + System.Diagnostics.Process.GetCurrentProcess().ProcessName);
        }

        internal bool RibbonLoaded { get; private set; }

        internal Commands Commands => _commands ?? throw new InvalidOperationException("Add-in not connected.");

        public void OnConnection(object application, ext_ConnectMode connectMode, object addInInst, ref Array custom)
        {
            try
            {
                _app = (Word.Application)application;
                _commands = new Commands(_app);
            }
            catch (Exception e)
            {
                Log.Error(nameof(OnConnection), e);
                throw;
            }

            // Expose an automation object via COMAddIns("MarkdownWord.Connect").Object (scripts, tests).
            try
            {
                addInInst.GetType().InvokeMember("Object", BindingFlags.SetProperty, null, addInInst,
                    new object[] { new Automation(this) });
            }
            catch (Exception)
            {
                // optional
            }
        }

        public void OnDisconnection(ext_DisconnectMode removeMode, ref Array custom)
        {
            _commands?.Dispose();
            _commands = null;
            _app = null;
        }

        public void OnAddInsUpdate(ref Array custom)
        {
        }

        public void OnStartupComplete(ref Array custom)
        {
        }

        public void OnBeginShutdown(ref Array custom)
        {
        }

        public string GetCustomUI(string ribbonId)
        {
            using var s = typeof(Connect).Assembly.GetManifestResourceStream("MarkdownWord.Ribbon.xml")!;
            using var reader = new StreamReader(s);
            return reader.ReadToEnd();
        }

        // ------------------------------------------------------------ ribbon callbacks

        public void OnRibbonLoad(IRibbonUI ribbon)
        {
            _ribbon = ribbon;
            RibbonLoaded = true;
        }

        public void OnAction(IRibbonControl control)
        {
            try
            {
                var c = Commands;
                switch (control.Id)
                {
                    case "mdwOpen": c.OpenMarkdownInteractive(); break;
                    case "mdwSaveAs": c.SaveAsMarkdownInteractive(); break;
                    case "mdwWelcome": c.OpenWelcome(); break;
                    case "mdwPaste": c.PasteMarkdownFromClipboard(); break;
                    case "mdwCopy": c.CopyMarkdownToClipboard(); break;
                    case "mdwInlineCode": c.ToggleInlineCode(); break;
                    case "mdwLink": c.InsertLink(); break;
                    case "mdwRule": c.InsertHorizontalLine(); break;
                    case "mdwSettings": c.ShowSettings(); break;
                    default:
                        if (!string.IsNullOrEmpty(control.Tag))
                            c.ApplyBlockStyle(control.Tag);
                        break;
                }
            }
            catch (Exception e)
            {
                // An exception escaping into Word could get the add-in disabled.
                Log.Error(control.Id, e);
                _commands?.ShowError(e);
            }
        }
    }
}
