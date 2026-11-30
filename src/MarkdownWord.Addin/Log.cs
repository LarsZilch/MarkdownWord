using System;
using System.IO;

namespace MarkdownWord.Addin
{
    /// <summary>Error log at %LOCALAPPDATA%\MarkdownWord\addin.log (Word swallows add-in exceptions).</summary>
    internal static class Log
    {
        public static void Error(string where, Exception e) => Write($"{where}: {e}");

        public static void Write(string message)
        {
            try
            {
                string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "MarkdownWord");
                Directory.CreateDirectory(dir);
                File.AppendAllText(Path.Combine(dir, "addin.log"), $"{DateTime.Now:s} {message}{Environment.NewLine}");
            }
            catch (IOException)
            {
            }
            catch (UnauthorizedAccessException)
            {
            }
        }
    }
}
