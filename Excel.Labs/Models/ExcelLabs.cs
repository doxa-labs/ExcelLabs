using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using Doxa.Labs.Excel.Internal;

namespace Doxa.Labs.Excel.Models
{
    /// <summary>
    /// Create Excel File Simple and Fast.
    /// </summary>
    public class ExcelLabs
    {
        /// <summary>
        /// Gets data as a Cellx List format and Save the Excel file as .xlsx
        /// </summary>
        /// <param name="title">File name without the .xlsx extension. It cannot contain path separators.</param>
        /// <param name="path">The folder to write the file into.</param>
        /// <param name="sheetName">Worksheet name. Characters Excel does not allow are replaced and the name is cut to 31 characters.</param>
        /// <param name="cells">The cells to write. They can be in any order.</param>
        /// <exception cref="NullCellListException">When <paramref name="cells"/> is null.</exception>
        /// <exception cref="ZeroIndexException">When a cell has a RowIndex lower than 1.</exception>
        /// <exception cref="ArgumentException">When the title, a column name or a value is not valid.</exception>
        public static void SaveFile(string title, string path, string sheetName, List<Cellx> cells)
        {
            Save(title, path, sheetName, cells, cleanXmlText: false, options: null);
        }

        /// <summary>
        /// Saves the cells as an .xlsx file with a sheet layout: column widths, row heights, merged cells and frozen panes.
        /// </summary>
        /// <param name="title">File name without the .xlsx extension. It cannot contain path separators.</param>
        /// <param name="path">The folder to write the file into.</param>
        /// <param name="sheetName">Worksheet name.</param>
        /// <param name="cells">The cells to write. They can be in any order and can carry a <see cref="Cellx.Style"/>.</param>
        /// <param name="options">Sheet layout. Null writes the default layout.</param>
        public static void SaveFile(string title, string path, string sheetName, List<Cellx> cells, SheetOptions? options)
        {
            Save(title, path, sheetName, cells, cleanXmlText: false, options);
        }

        /// <summary>
        /// Gets data as a Cellx List format and Save the Excel file as .xlsx + cleans potential not-allowed XML characters
        /// </summary>
        /// <param name="title">File name without the .xlsx extension. It cannot contain path separators.</param>
        /// <param name="path">The folder to write the file into.</param>
        /// <param name="sheetName">Worksheet name. Characters Excel does not allow are replaced and the name is cut to 31 characters.</param>
        /// <param name="cells">The cells to write. Each value passes through <see cref="CleanTextForXml"/>.</param>
        /// <exception cref="NullCellListException">When <paramref name="cells"/> is null.</exception>
        /// <exception cref="ZeroIndexException">When a cell has a RowIndex lower than 1.</exception>
        /// <exception cref="ArgumentException">When the title or a column name is not valid.</exception>
        public static void SaveFileWithCleanXmlText(string title, string path, string sheetName, List<Cellx> cells)
        {
            Save(title, path, sheetName, cells, cleanXmlText: true, options: null);
        }

        /// <summary>
        /// Same as <see cref="SaveFile(string, string, string, List{Cellx}, SheetOptions)"/>, and each value passes through <see cref="CleanTextForXml"/>.
        /// </summary>
        /// <param name="title">File name without the .xlsx extension. It cannot contain path separators.</param>
        /// <param name="path">The folder to write the file into.</param>
        /// <param name="sheetName">Worksheet name.</param>
        /// <param name="cells">The cells to write.</param>
        /// <param name="options">Sheet layout. Null writes the default layout.</param>
        public static void SaveFileWithCleanXmlText(string title, string path, string sheetName, List<Cellx> cells, SheetOptions? options)
        {
            Save(title, path, sheetName, cells, cleanXmlText: true, options);
        }

        /// <summary>
        /// Writes the .xlsx file into a stream, for example an HTTP response or a MemoryStream. The stream stays open.
        /// </summary>
        /// <param name="stream">A writable stream.</param>
        /// <param name="sheetName">Worksheet name.</param>
        /// <param name="cells">The cells to write. They can be in any order.</param>
        /// <param name="cleanXmlText">True to pass each value through <see cref="CleanTextForXml"/>.</param>
        /// <param name="options">Sheet layout. Null writes the default layout.</param>
        public static void SaveToStream(Stream stream, string sheetName, IEnumerable<Cellx> cells, bool cleanXmlText = false, SheetOptions? options = null)
        {
            if (stream == null)
            {
                throw new ArgumentNullException(nameof(stream));
            }

            WorkbookModel workbook = Build(sheetName, cells, cleanXmlText, options);
            XlsxWriter.Write(stream, workbook);
        }

        /// <summary>
        /// Returns the .xlsx file as a byte array, for example to return it from a web API.
        /// </summary>
        /// <param name="sheetName">Worksheet name.</param>
        /// <param name="cells">The cells to write. They can be in any order.</param>
        /// <param name="cleanXmlText">True to pass each value through <see cref="CleanTextForXml"/>.</param>
        /// <param name="options">Sheet layout. Null writes the default layout.</param>
        public static byte[] ToBytes(string sheetName, IEnumerable<Cellx> cells, bool cleanXmlText = false, SheetOptions? options = null)
        {
            using (var buffer = new MemoryStream())
            {
                SaveToStream(buffer, sheetName, cells, cleanXmlText, options);
                return buffer.ToArray();
            }
        }

        /// <summary>
        /// Cleans potential not-allowed XML characters
        /// </summary>
        /// <param name="text">The text to clean. HTML entities such as &amp;amp; are decoded.</param>
        /// <returns>The cleaned text, or "-" when the text is null or empty.</returns>
        public static string CleanTextForXml(string? text)
        {
            if (string.IsNullOrEmpty(text))
            {
                return "-";
            }

            try
            {
                string clean = System.Net.WebUtility.HtmlDecode(text);
                var sb = new System.Text.StringBuilder(clean.Length);
                for (int i = 0; i < clean.Length; i++)
                {
                    char ch = clean[i];
                    if (char.IsHighSurrogate(ch) && i + 1 < clean.Length && char.IsLowSurrogate(clean[i + 1]))
                    {
                        // keep emoji and other characters outside the BMP
                        sb.Append(ch).Append(clean[++i]);
                    }
                    else if (System.Xml.XmlConvert.IsXmlChar(ch))
                    {
                        sb.Append(ch);
                    }
                }

                return sb.ToString();
            }
            catch
            {
                return "-";
            }
        }

        /// <summary>
        /// Convert integers to string like 1 to A, 2 to B, 3 to C. You can write your text in different columns by using this function
        /// Find details https://stackoverflow.com/questions/181596/how-to-convert-a-column-number-e-g-127-into-an-excel-column-e-g-aa
        /// </summary>
        /// <param name="columnIndex">Column number, starting from 1.</param>
        /// <returns>Column letters, or an empty string when the number is lower than 1.</returns>
        public static string ColumnIndexToColumnLetter(int columnIndex)
        {
            return CellReference.ColumnLetters(columnIndex);
        }

        /// <summary>
        /// Convert column letters to a number like A to 1, Z to 26, AA to 27. Letters are not case sensitive.
        /// </summary>
        /// <param name="columnLetter">Column letters, from A to XFD.</param>
        /// <returns>Column number, or 0 when the letters are not a valid Excel column.</returns>
        public static int ColumnLetterToColumnIndex(string columnLetter)
        {
            return CellReference.ColumnIndex(columnLetter);
        }

        private static void Save(string title, string path, string sheetName, List<Cellx> cells, bool cleanXmlText, SheetOptions? options)
        {
            // Build first: invalid input throws before any file is created.
            WorkbookModel workbook = Build(sheetName, cells, cleanXmlText, options);
            string fullPath = Path.Combine(path, ValidateTitle(title) + ".xlsx");

            using (var file = new FileStream(fullPath, FileMode.Create, FileAccess.Write, FileShare.None))
            {
                XlsxWriter.Write(file, workbook);
            }
        }

        private static WorkbookModel Build(string sheetName, IEnumerable<Cellx>? cells, bool cleanXmlText, SheetOptions? options)
        {
            // check for null cell list
            if (cells == null)
            {
                throw new NullCellListException("Cell List cannot be null.");
            }

            var workbook = new WorkbookModel();
            var sheet = new SheetModel(SheetNames.Sanitize(sheetName));

            // ordered cells (no column name) go after the last used column of the same row
            var lastColumnOfRow = new Dictionary<int, int>();

            foreach (Cellx item in cells)
            {
                if (item == null)
                {
                    throw new NullCellListException("Cell List cannot contain null cells.");
                }

                // check for rowindex == 0
                if (item.RowIndex < 1)
                {
                    throw new ZeroIndexException("RowIndex should be greater than 0. It starts from 1.");
                }

                if (item.RowIndex > ExcelLimits.MaxRows)
                {
                    throw new ArgumentOutOfRangeException(nameof(cells), $"RowIndex {item.RowIndex} is above the Excel limit of {ExcelLimits.MaxRows} rows.");
                }

                int column = ResolveColumn(item, lastColumnOfRow);
                lastColumnOfRow.TryGetValue(item.RowIndex, out int lastUsed);
                lastColumnOfRow[item.RowIndex] = Math.Max(lastUsed, column);

                string value = cleanXmlText ? CleanTextForXml(item.Value) : item.Value ?? "";
                CellModel cell = ResolveCell(value, CellReference.Create(column, item.RowIndex));
                cell.Style = workbook.Styles.Register(item.Style);
                sheet.Set(item.RowIndex, column, cell);
            }

            sheet.ApplyOptions(options, workbook.Styles);
            workbook.Sheets.Add(sheet);
            return workbook;
        }

        private static int ResolveColumn(Cellx item, Dictionary<int, int> lastColumnOfRow)
        {
            if (Cellx.IsOrdered(item.ColumnName))
            {
                lastColumnOfRow.TryGetValue(item.RowIndex, out int last);
                if (last >= ExcelLimits.MaxColumns)
                {
                    throw new ArgumentOutOfRangeException(nameof(item), $"Row {item.RowIndex} has more than {ExcelLimits.MaxColumns} columns, the Excel limit.");
                }
                return last + 1;
            }

            int column = CellReference.ColumnIndex(item.ColumnName.Trim());
            if (column == 0)
            {
                throw new ArgumentException($"'{item.ColumnName}' is not a valid column name (row {item.RowIndex}). Use letters from A to XFD, or leave it empty for the next column.");
            }
            return column;
        }

        // xsd:double without the INF/NaN forms. Thousand separators and decimal commas are text.
        private static readonly Regex NumberPattern =
            new Regex(@"^\s*[+-]?(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?\s*$", RegexOptions.CultureInvariant);

        /// <summary>
        /// Detects the correct value type. A value is a number only in the invariant format (1500, -2.5, 1e3),
        /// so the result does not depend on the machine's culture.
        /// </summary>
        private static CellModel ResolveCell(string value, string reference)
        {
            if (value.Length == 0)
            {
                return new CellModel { Kind = CellKind.Empty };
            }

            if (NumberPattern.IsMatch(value)
                && double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double number)
                && !double.IsInfinity(number) && !double.IsNaN(number))
            {
                return new CellModel { Kind = CellKind.Number, Text = number.ToString("R", CultureInfo.InvariantCulture) };
            }

            XmlText.EnsureValid(value, $"The value of cell {reference}");
            if (value.Length > ExcelLimits.MaxCellTextLength)
            {
                throw new ArgumentException($"The value of cell {reference} has {value.Length} characters. Excel allows at most {ExcelLimits.MaxCellTextLength}.");
            }

            return new CellModel { Kind = CellKind.String, Text = value };
        }

        // Windows device names. Rejected on every platform so a title behaves the same everywhere.
        private static readonly Regex ReservedFileName =
            new Regex(@"^(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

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
