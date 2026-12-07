using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using Doxa.Labs.Excel.Internal;

namespace Doxa.Labs.Excel.Models
{
    /// <summary>
    /// Writes one sheet row by row straight into the file, so memory stays flat even for millions of rows.
    /// Values keep their type as in <see cref="Cellx(int, object, string)"/>; text is never turned into numbers.
    /// Dispose the writer to finish the file.
    /// </summary>
    /// <example>
    /// <code>
    /// using (var writer = ExcelStreamWriter.CreateFile("big", path, "Data"))
    /// {
    ///     writer.Options.FreezeRows = 1;
    ///     writer.WriteHeader("Id", "Name", "Amount");
    ///     foreach (var order in orders)
    ///     {
    ///         writer.WriteRow(order.Id, order.Name, order.Amount);
    ///     }
    /// }
    /// </code>
    /// </example>
    public sealed class ExcelStreamWriter : IDisposable
    {
        private static readonly CellStyle HeaderStyle = new CellStyle { Bold = true };

        private readonly ZipArchive _zip;
        private readonly Stream? _ownedStream;
        private readonly WorkbookModel _workbook = new WorkbookModel();
        private readonly SheetModel _sheet;
        private StreamWriter? _writer;
        private bool _disposed;

        /// <summary>Creates a writer that writes into a stream.</summary>
        /// <param name="stream">A writable stream. Non-seekable streams such as HTTP responses work.</param>
        /// <param name="sheetName">Worksheet name.</param>
        /// <param name="leaveOpen">True keeps the stream open after the writer is disposed.</param>
        public ExcelStreamWriter(Stream stream, string sheetName = "Sheet1", bool leaveOpen = true)
            : this(stream, sheetName, leaveOpen, ownsStream: false)
        {
        }

        private ExcelStreamWriter(Stream stream, string sheetName, bool leaveOpen, bool ownsStream)
        {
            if (stream == null)
            {
                throw new ArgumentNullException(nameof(stream));
            }
            if (!stream.CanSeek)
            {
                stream = new PositionCountingStream(stream, leaveOpen || ownsStream);
                leaveOpen = false;
            }
            _zip = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen || ownsStream);
            _ownedStream = ownsStream ? stream : null;
            _sheet = new SheetModel(SheetNames.Sanitize(sheetName));
            _workbook.Sheets.Add(_sheet);
        }

        /// <summary>Creates a writer for path/title.xlsx.</summary>
        /// <param name="title">File name without the .xlsx extension. It cannot contain path separators.</param>
        /// <param name="path">The folder to write the file into.</param>
        /// <param name="sheetName">Worksheet name.</param>
        public static ExcelStreamWriter CreateFile(string title, string path, string sheetName = "Sheet1")
        {
            var file = FileOutput.Open(title, path);
            try
            {
                return new ExcelStreamWriter(file, sheetName, leaveOpen: false, ownsStream: true);
            }
            catch
            {
                file.Dispose();
                throw;
            }
        }

        /// <summary>
        /// Sheet layout and rules. Set column widths, frozen panes, grid lines and <see cref="PrintSettings.FitToPageWidth"/>
        /// before the first row: they are written at the top of the sheet. Other rules can be added any time before Dispose. <see cref="SheetOptions.AutoFitColumns"/> is ignored,
        /// because the rows are not kept in memory.
        /// </summary>
        public SheetOptions Options { get; } = new SheetOptions();

        /// <summary>Title, subject, author, company and keywords shown in File &gt; Info.</summary>
        public DocumentProperties Properties { get; } = new DocumentProperties();

        /// <summary>True passes every text value through <see cref="ExcelLabs.CleanTextForXml"/>.</summary>
        public bool CleanXmlText { get; set; }

        /// <summary>Number of rows written so far.</summary>
        public int RowCount { get; private set; }

        /// <summary>Writes a bold header row.</summary>
        public void WriteHeader(params string[] headers)
        {
            WriteRow(headers, HeaderStyle);
        }

        /// <summary>Writes the next row. A null value leaves its cell empty.</summary>
        public void WriteRow(params object?[] values)
        {
            WriteRow((IEnumerable<object?>)values, null);
        }

        /// <summary>Writes the next row with one style for all of its cells.</summary>
        /// <param name="values">The values, one per column. A null value leaves its cell empty.</param>
        /// <param name="style">Style for the cells of this row. Null keeps the default look.</param>
        public void WriteRow(IEnumerable<object?> values, CellStyle? style = null)
        {
            if (_disposed)
            {
                throw new ObjectDisposedException(nameof(ExcelStreamWriter));
            }
            if (values == null)
            {
                throw new ArgumentNullException(nameof(values));
            }
            if (RowCount >= ExcelLimits.MaxRows)
            {
                throw new InvalidOperationException($"Excel has {ExcelLimits.MaxRows} rows. Start a new file for more.");
            }

            StreamWriter w = Start();
            int row = RowCount + 1;
            int linksBefore = _sheet.Hyperlinks.Count;

            // Resolve the whole row first: a bad value must not leave half a row in the file.
            var cells = new List<(string Reference, CellModel Cell)>();
            try
            {
                int column = 0;
                foreach (object? value in values)
                {
                    column++;
                    if (column > ExcelLimits.MaxColumns)
                    {
                        throw new ArgumentException($"Row {row} has more than {ExcelLimits.MaxColumns} columns, the Excel limit.", nameof(values));
                    }
                    if (value == null)
                    {
                        continue;
                    }
                    string reference = CellReference.Create(column, row);
                    cells.Add((reference, SheetBuilder.ResolveTyped(value, reference, style, _workbook, _sheet, CleanXmlText)));
                }
            }
            catch
            {
                // links of the rejected row are not written either
                _sheet.Hyperlinks.RemoveRange(linksBefore, _sheet.Hyperlinks.Count - linksBefore);
                throw;
            }

            XlsxWriter.WriteRowStart(w, row, 0);
            foreach (var (reference, cell) in cells)
            {
                XlsxWriter.WriteCell(w, reference, cell, null);
            }
            w.Write("</row>");
            RowCount = row;
        }

        private StreamWriter Start()
        {
            if (_writer != null)
            {
                return _writer;
            }

            _sheet.ApplyOptions(Options, _workbook.Styles);
            ZipArchiveEntry entry = _zip.CreateEntry("xl/worksheets/sheet1.xml", CompressionLevel.Optimal);
            _writer = new StreamWriter(entry.Open(), XlsxWriter.Utf8, 64 * 1024);
            _writer.Write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n");
            XlsxWriter.WriteSheetStart(_writer, _sheet);
            return _writer;
        }

        /// <summary>Finishes the sheet and writes the rest of the file.</summary>
        public void Dispose()
        {
            if (_disposed)
            {
                return;
            }
            _disposed = true;

            try
            {
                // check user input before writing the end of the file
                Properties.Validate();
                StreamWriter w = Start();
                // rules added after the first row still count: they are written at the end of the sheet
                _sheet.ApplyLateOptions(Options, _workbook.Styles);
                var rels = SheetRelationships.For(_sheet, 1);
                XlsxWriter.WriteSheetEnd(w, _sheet, rels);
                w.Dispose();

                if (rels.Items.Count > 0)
                {
                    XlsxWriter.WritePart(_zip, "xl/worksheets/_rels/sheet1.xml.rels", rels.Write);
                }
                _workbook.Properties = Properties;
                XlsxWriter.WriteWorkbookParts(_zip, _workbook, hasSharedStrings: false);
            }
            finally
            {
                _zip.Dispose();
                _ownedStream?.Dispose();
            }
        }
    }
}
