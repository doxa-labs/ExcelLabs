using System;
using System.IO;
using System.Linq;
using Doxa.Labs.Excel.Models;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using Xunit;

namespace Excel.Labs.Tests
{
    /// <summary>
    /// Tests in this collection run alone, after the parallel collections: <see cref="GC.GetTotalMemory(bool)"/>
    /// measures the whole process, so tests running in parallel would add their allocations.
    /// Every test that measures process memory must join this collection.
    /// </summary>
    [CollectionDefinition(Name, DisableParallelization = true)]
    public sealed class MemoryCollection
    {
        public const string Name = "Memory measurement";
    }

    /// <summary>Memory use of the streaming writer.</summary>
    [Collection(MemoryCollection.Name)]
    public class MemoryTests
    {
        [Fact]
        public void StreamWriter_HundredThousandRows_StaysSmallInMemory()
        {
            var buffer = new MemoryStream();
            long before = GC.GetTotalMemory(true);
            using (var writer = new ExcelStreamWriter(buffer, "Big"))
            {
                writer.WriteHeader("Id", "Name", "Amount", "Date");
                var date = new DateTime(2026, 1, 1);
                for (int i = 1; i <= 100000; i++)
                {
                    writer.WriteRow(i, "Customer " + i, i * 1.5, date);
                }
            }
            long grown = GC.GetTotalMemory(true) - before - buffer.Capacity;
            Assert.True(grown < 20_000_000, $"memory grew by {grown:N0} bytes");

            using (var dir = new TempFolder())
            {
                File.WriteAllBytes(dir.File("big"), buffer.ToArray());
                using (var doc = SpreadsheetDocument.Open(dir.File("big"), false))
                {
                    Assert.Equal(100001, doc.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Row>().Count());
                }
            }
        }
    }
}
