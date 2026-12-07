using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;
using Xunit;

namespace Excel.Labs.Tests
{
    /// <summary>
    /// Reads and validates generated .xlsx files with the official Open XML SDK (test-only dependency).
    /// </summary>
    internal static class XlsxAssert
    {
        /// <summary>Fails the test when the file breaks the Open XML schema.</summary>
        public static void IsValid(string path)
        {
            using (var doc = SpreadsheetDocument.Open(path, false))
            {
                var errors = new OpenXmlValidator().Validate(doc).ToList();
                Assert.True(errors.Count == 0,
                    "Schema errors:" + Environment.NewLine +
                    string.Join(Environment.NewLine, errors.Select(e => $"{e.Path?.XPath}: {e.Description}")));
            }
        }

        /// <summary>Returns the cells of a sheet as reference → (type, text).</summary>
        public static Dictionary<string, (string Type, string Text)> ReadCells(string path, int sheetIndex = 0)
        {
            using (var doc = SpreadsheetDocument.Open(path, false))
            {
                var wb = doc.WorkbookPart!;
                var sheet = wb.Workbook!.Sheets!.Elements<Sheet>().ElementAt(sheetIndex);
                var part = (WorksheetPart)wb.GetPartById(sheet.Id!);
                var shared = wb.SharedStringTablePart?.SharedStringTable!.Elements<SharedStringItem>().ToList();

                var result = new Dictionary<string, (string, string)>();
                foreach (var cell in part.Worksheet!.Descendants<Cell>())
                {
                    string type = cell.DataType?.InnerText ?? "n";
                    string text;
                    if (type == "inlineStr")
                    {
                        text = cell.InlineString?.InnerText ?? "";
                    }
                    else if (type == "s" && shared != null)
                    {
                        text = shared[int.Parse(cell.CellValue!.Text)].InnerText;
                    }
                    else
                    {
                        text = cell.CellFormula != null ? "=" + cell.CellFormula.Text : cell.CellValue?.Text ?? "";
                    }
                    result[cell.CellReference?.Value ?? "?"] = (type, text);
                }
                return result;
            }
        }
    }

    /// <summary>A temporary folder that is deleted after the test.</summary>
    internal sealed class TempFolder : IDisposable
    {
        public string Path { get; } = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "ExcelLabsTests", Guid.NewGuid().ToString("N"));

        public TempFolder() => Directory.CreateDirectory(Path);

        public string File(string title) => System.IO.Path.Combine(Path, title + ".xlsx");

        public void Dispose()
        {
            try { Directory.Delete(Path, true); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }
    }
}
