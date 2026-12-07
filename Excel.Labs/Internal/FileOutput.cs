using System;
using System.IO;
using System.Text.RegularExpressions;

namespace Doxa.Labs.Excel.Internal
{
    /// <summary>Writes a workbook to path/title.xlsx after checking the title is a plain file name.</summary>
    internal static class FileOutput
    {
        // Windows device names. Rejected on every platform so a title behaves the same everywhere.
        private static readonly Regex ReservedFileName =
            new Regex(@"^(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        public static void Write(string title, string path, WorkbookModel workbook)
        {
            using (FileStream file = Open(title, path))
            {
                XlsxWriter.Write(file, workbook);
            }
        }

        /// <summary>Creates (or replaces) path/title.xlsx after checking the title.</summary>
        public static FileStream Open(string title, string path)
        {
            string fullPath = Path.Combine(path, ValidateTitle(title) + ".xlsx");
            return new FileStream(fullPath, FileMode.Create, FileAccess.Write, FileShare.None);
        }

        private static string ValidateTitle(string title)
        {
            if (string.IsNullOrWhiteSpace(title))
            {
                throw new ArgumentException("Title cannot be empty.", nameof(title));
            }

            // The title is a file name: separators or ".." would write outside the target folder.
            bool invalid = title.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0
                || title.IndexOf('/') >= 0 || title.IndexOf('\\') >= 0
                || title == "." || title == ".."
                || ReservedFileName.IsMatch(title);
            if (invalid)
            {
                throw new ArgumentException($"Title '{title}' is not a valid file name. Remove path separators and characters such as : * ? \" < > |.", nameof(title));
            }
            return title;
        }
    }
}
