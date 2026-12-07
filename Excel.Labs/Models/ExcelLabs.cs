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

        /// <summary>
        /// Saves a list as an .xlsx file with one table: a header row from the property names, then one row per item.
        /// The header row is frozen and the columns are auto-fitted.
        /// </summary>
        /// <typeparam name="T">The item type. Its public readable properties become columns.</typeparam>
        /// <param name="title">File name without the .xlsx extension. It cannot contain path separators.</param>
        /// <param name="path">The folder to write the file into.</param>
        /// <param name="sheetName">Worksheet name.</param>
        /// <param name="items">The rows.</param>
        /// <param name="options">Excel table or plain cells, name and style. Null writes an Excel table.</param>
        public static void SaveList<T>(string title, string path, string sheetName, IEnumerable<T> items, TableOptions? options = null)
        {
            ListWorkbook(sheetName, items, options).SaveFile(title, path);
        }

        /// <summary>
        /// Returns a list as .xlsx bytes with one table, for example to return it from a web API.
        /// </summary>
        /// <typeparam name="T">The item type. Its public readable properties become columns.</typeparam>
        /// <param name="sheetName">Worksheet name.</param>
        /// <param name="items">The rows.</param>
        /// <param name="options">Excel table or plain cells, name and style. Null writes an Excel table.</param>
        public static byte[] ListToBytes<T>(string sheetName, IEnumerable<T> items, TableOptions? options = null)
        {
            return ListWorkbook(sheetName, items, options).ToBytes();
        }

        private static ExcelWorkbook ListWorkbook<T>(string sheetName, IEnumerable<T> items, TableOptions? options)
        {
            var workbook = new ExcelWorkbook();
            ExcelSheet sheet = workbook.AddSheet(sheetName);
            sheet.Options.FreezeRows = 1;
            sheet.Options.AutoFitColumns = true;
            sheet.AddTable(items, "A1", options);
            return workbook;
        }

        private static void Save(string title, string path, string sheetName, List<Cellx> cells, bool cleanXmlText, SheetOptions? options)
        {
            // Build first: invalid input throws before any file is created.
            WorkbookModel workbook = Build(sheetName, cells, cleanXmlText, options);
            FileOutput.Write(title, path, workbook);
        }

        private static WorkbookModel Build(string sheetName, IEnumerable<Cellx>? cells, bool cleanXmlText, SheetOptions? options)
        {
            var workbook = new WorkbookModel();
            SheetBuilder.Add(workbook, sheetName, cells, cleanXmlText, options, Array.Empty<TableDefinition>());
            SheetBuilder.ValidateInternalLinks(workbook);
            return workbook;
        }
    }
}
