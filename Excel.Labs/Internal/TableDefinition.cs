using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using Doxa.Labs.Excel.Models;

namespace Doxa.Labs.Excel.Internal
{
    /// <summary>An Excel table (ListObject) requested on a sheet.</summary>
    internal sealed class TableDefinition
    {
        public TableDefinition(CellRange range, List<string> columns, TableOptions options)
        {
            Range = range;
            Columns = columns;
            Name = options.Name?.Trim();
            Style = options.Style;
            ShowRowStripes = options.ShowRowStripes;
            ShowColumnStripes = options.ShowColumnStripes;
            ShowFirstColumn = options.ShowFirstColumn;
            ShowLastColumn = options.ShowLastColumn;
        }

        public CellRange Range { get; }
        public List<string> Columns { get; }
        public string? Name { get; }
        public string? Style { get; }
        public bool ShowRowStripes { get; }
        public bool ShowColumnStripes { get; }
        public bool ShowFirstColumn { get; }
        public bool ShowLastColumn { get; }

        private static readonly Regex NamePattern = new Regex(@"^[A-Za-z_\\][A-Za-z0-9_.]{0,254}$", RegexOptions.CultureInvariant);
        private static readonly Regex LooksLikeReference = new Regex(@"^([A-Za-z]{1,3}[0-9]+|[Rr][0-9]*[Cc][0-9]*|[RrCc])$", RegexOptions.CultureInvariant);
        private static readonly Regex StylePattern = new Regex(
            "^TableStyle(Light([1-9]|1[0-9]|2[01])|Medium([1-9]|1[0-9]|2[0-8])|Dark([1-9]|1[01]))$", RegexOptions.CultureInvariant);

        /// <summary>Table names are used in formulas: letters, digits, "_" and ".", not a cell reference.</summary>
        public static void ValidateName(string? name)
        {
            if (name == null)
            {
                return;
            }
            string trimmed = name.Trim();
            if (!NamePattern.IsMatch(trimmed) || LooksLikeReference.IsMatch(trimmed))
            {
                throw new ArgumentException(
                    $"'{name}' is not a valid table name. Start with a letter or '_', use letters, digits, '_' or '.', no spaces, and do not use a cell reference such as A1.");
            }
        }

        public static void ValidateStyle(string? style)
        {
            if (style != null && !StylePattern.IsMatch(style))
            {
                throw new ArgumentException(
                    $"'{style}' is not a built-in table style. Use TableStyleLight1-21, TableStyleMedium1-28 or TableStyleDark1-11.");
            }
        }

        /// <summary>
        /// Table headers must be unique (not case sensitive), non-empty, single-line text.
        /// Empty headers become Column1, duplicates get 2, 3, ...
        /// </summary>
        public static List<string> UniqueHeaders(IEnumerable<string> headers)
        {
            var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var result = new List<string>();
            int position = 0;
            foreach (string raw in headers)
            {
                position++;
                string header = XmlText.RemoveInvalid(raw ?? "").Replace("\r\n", " ").Replace('\n', ' ').Replace('\r', ' ').Trim();
                if (header.Length == 0)
                {
                    header = "Column" + position;
                }
                if (header.Length > 255)
                {
                    header = header.Substring(0, 255);
                }

                string candidate = header;
                for (int n = 2; !used.Add(candidate); n++)
                {
                    candidate = header + n;
                }
                result.Add(candidate);
            }
            return result;
        }
    }
}
