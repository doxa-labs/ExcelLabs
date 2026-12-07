using System;
using System.Collections.Generic;
using System.IO;
using Doxa.Labs.Excel.Internal;

namespace Doxa.Labs.Excel.Models
{
    /// <summary>
    /// A workbook with one or more sheets. Use it when one sheet is not enough,
    /// or to write lists and tables with <see cref="ExcelSheet.AddTable{T}"/>.
    /// </summary>
    /// <example>
    /// <code>
    /// var workbook = new ExcelWorkbook();
    /// workbook.AddSheet("Customers").AddTable(customers);
    /// workbook.AddSheet("Orders").AddTable(orders);
    /// workbook.SaveFile("report", path);
    /// </code>
    /// </example>
    public class ExcelWorkbook
    {
        private readonly List<ExcelSheet> _sheets = new List<ExcelSheet>();

        /// <summary>The sheets in the order they appear in Excel.</summary>
        public IReadOnlyList<ExcelSheet> Sheets => _sheets;

        /// <summary>Title, subject, author, company and keywords shown in File &gt; Info.</summary>
        public DocumentProperties Properties { get; } = new DocumentProperties();

        /// <summary>True passes every text value through <see cref="ExcelLabs.CleanTextForXml"/> when saving.</summary>
        public bool CleanXmlText { get; set; }

        /// <summary>
        /// Adds a sheet. Characters Excel does not allow are replaced and the name is cut to 31 characters.
        /// </summary>
        /// <param name="name">Sheet name. It must be unique in the workbook (not case sensitive).</param>
        /// <exception cref="ArgumentException">When another sheet has the same name.</exception>
        public ExcelSheet AddSheet(string name)
        {
            string sanitized = SheetNames.Sanitize(name, "Sheet" + (_sheets.Count + 1));
            foreach (ExcelSheet existing in _sheets)
            {
                if (string.Equals(existing.Name, sanitized, StringComparison.OrdinalIgnoreCase))
                {
                    throw new ArgumentException($"The workbook already has a sheet named '{existing.Name}'. Sheet names must be unique.", nameof(name));
                }
            }

            var sheet = new ExcelSheet(sanitized);
            _sheets.Add(sheet);
            return sheet;
        }

        /// <summary>Saves the workbook as path/title.xlsx.</summary>
        /// <param name="title">File name without the .xlsx extension. It cannot contain path separators.</param>
        /// <param name="path">The folder to write the file into.</param>
        public void SaveFile(string title, string path)
        {
            WorkbookModel model = Build();
            FileOutput.Write(title, path, model);
        }

        /// <summary>Writes the workbook into a stream. The stream stays open.</summary>
        /// <param name="stream">A writable stream.</param>
        public void SaveToStream(Stream stream)
        {
            if (stream == null)
            {
                throw new ArgumentNullException(nameof(stream));
            }
            XlsxWriter.Write(stream, Build());
        }

        /// <summary>Returns the workbook as a byte array, for example to return it from a web API.</summary>
        public byte[] ToBytes()
        {
            using (var buffer = new MemoryStream())
            {
                SaveToStream(buffer);
                return buffer.ToArray();
            }
        }

        private WorkbookModel Build()
        {
            foreach (string? value in new[] { Properties.Title, Properties.Subject, Properties.Author, Properties.Company, Properties.Keywords })
            {
                if (value != null)
                {
                    XmlText.EnsureValid(value, "A document property");
                }
            }
            var model = new WorkbookModel { Properties = Properties };
            if (_sheets.Count == 0)
            {
                // Excel cannot open a workbook without sheets
                SheetBuilder.Add(model, "Sheet1", new List<Cellx>(), CleanXmlText, null, new List<TableDefinition>());
            }
            foreach (ExcelSheet sheet in _sheets)
            {
                SheetBuilder.Add(model, sheet.Name, sheet.Cells, CleanXmlText, sheet.Options, sheet.Tables);
            }
            SheetBuilder.ValidateInternalLinks(model);
            return model;
        }
    }
}
