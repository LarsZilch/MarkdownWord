using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using MarkdownWord.Core;

namespace MarkdownWord.Addin
{
    /// <summary>Persists <see cref="ConversionSettings"/> in %APPDATA%\MarkdownWord\settings.ini.</summary>
    internal static class SettingsStore
    {
        public static string Folder =>
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "MarkdownWord");

        private static string FilePath => Path.Combine(Folder, "settings.ini");

        public static ConversionSettings Load()
        {
            var s = new ConversionSettings();
            try
            {
                if (!File.Exists(FilePath))
                    return s;
                var values = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                foreach (var line in File.ReadAllLines(FilePath, Encoding.UTF8))
                {
                    int eq = line.IndexOf('=');
                    if (eq > 0)
                        values[line.Substring(0, eq).Trim()] = line.Substring(eq + 1).Trim();
                }

                bool Flag(string key) => values.TryGetValue(key, out var v) && v == "1";
                s.KeepParagraphOnSingleLine = Flag(nameof(s.KeepParagraphOnSingleLine));
                s.NoEmptyLinesBetweenListItems = Flag(nameof(s.NoEmptyLinesBetweenListItems));
                s.CompactIndent = Flag(nameof(s.CompactIndent));
                s.PreserveHtml = Flag(nameof(s.PreserveHtml));
                s.CodeFence = Flag("TildeFences") ? CodeFenceStyle.Tildes : CodeFenceStyle.Backticks;
                if (values.TryGetValue(nameof(s.MediaFolder), out var media) && media.Length > 0)
                    s.MediaFolder = media;
            }
            catch (IOException)
            {
            }
            catch (UnauthorizedAccessException)
            {
            }
            return s;
        }

        public static void Save(ConversionSettings s)
        {
            string B(bool b) => b ? "1" : "0";
            Directory.CreateDirectory(Folder);
            File.WriteAllLines(FilePath, new[]
            {
                $"{nameof(s.KeepParagraphOnSingleLine)}={B(s.KeepParagraphOnSingleLine)}",
                $"{nameof(s.NoEmptyLinesBetweenListItems)}={B(s.NoEmptyLinesBetweenListItems)}",
                $"{nameof(s.CompactIndent)}={B(s.CompactIndent)}",
                $"TildeFences={B(s.CodeFence == CodeFenceStyle.Tildes)}",
                $"{nameof(s.PreserveHtml)}={B(s.PreserveHtml)}",
                $"{nameof(s.MediaFolder)}={s.MediaFolder}",
            }, new UTF8Encoding(false));
        }
    }
}
