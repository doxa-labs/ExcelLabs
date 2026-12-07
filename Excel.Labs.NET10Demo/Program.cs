// import Doxa Labs Excel package
using Doxa.Labs.Excel.Models;

// See https://aka.ms/new-console-template for more information
Console.WriteLine("Hello to new .NET10 Console Template!");

// define variables
string title = "Excel Labs NuGet " + DateTime.Now.ToString("dd.MM.yyyy HH.mm.ss");
string sheetName = "Simple and Fast";

// TODO: create a folder named Files to run this demo
// TODO: or, you may change the path
// TODO: full path: C:\Users\...\ExcelLabs\Excel.Labs.NET10Demo\bin\Debug\net10.0\Files
string path = AppDomain.CurrentDomain.BaseDirectory + @"Files\";

if (!Directory.Exists(path))
{
    Directory.CreateDirectory(path);
}

// 1. create a cell list
List<Cellx> cells = [];

// 2. values as an array
List<string> languages =
[
    "Java", // A
    "C#", // B
    "Javascript", // C
    "Swift", // D
    "Php", // E
    "Python", // F
    "Go", // G
    "Swift", // H
    "", // I
    "", // J
    "", // K
    "Objective-C", // L
    "C++", // M
    "F#", // N
    "2024 June" // O
];

foreach (string lang in languages)
{
    // no column name for ordered columns
    cells.Add(new Cellx(1, lang));
}

// 3. single value with column name
cells.Add(new Cellx(2, "Fortran", "A"));
cells.Add(new Cellx(2, "Cobol", "D"));
cells.Add(new Cellx(2, "Pascal", "I"));

// 4. single value without column name
cells.Add(new Cellx(3, "Visual Studio"));
cells.Add(new Cellx(3, "Webstorm"));
cells.Add(new Cellx(3, "Xcode"));
cells.Add(new Cellx(3, "Notepad"));

// call save function
ExcelLabs.SaveFile(title, path, sheetName, cells);

// call safe save function
ExcelLabs.SaveFileWithCleanXmlText(title, path, sheetName, cells);

// v4.0.0: numbers are culture independent, so "1,500" stays text and 1500 is a number
cells.Add(new Cellx(4, "Invariant number"));
cells.Add(new Cellx(4, "1500.75"));
cells.Add(new Cellx(4, "Text with comma"));
cells.Add(new Cellx(4, "1,500"));

// v4.0.0: get the file as bytes, for example to return it from a web API
byte[] bytes = ExcelLabs.ToBytes(sheetName, cells);
File.WriteAllBytes(Path.Combine(path, title + " (bytes).xlsx"), bytes);
Console.WriteLine("ToBytes: " + bytes.Length + " bytes");

// v4.0.0: write into any stream, for example an HTTP response body
using (var stream = File.Create(Path.Combine(path, title + " (stream).xlsx")))
{
    ExcelLabs.SaveToStream(stream, sheetName, cells);
}

// v4.0.0: convert column letters to a number like AB to 28
Console.WriteLine("AB to column index: " + ExcelLabs.ColumnLetterToColumnIndex("AB")); // 28

// clean not-allowed XML characters
string safeToWriteText = ExcelLabs.CleanTextForXml(title + " safe");
Console.WriteLine("Safe text: " + safeToWriteText);

// convert integer to Excel Column Letter like 1 to A
string excelColumnLetter1 = ExcelLabs.ColumnIndexToColumnLetter(1);
Console.WriteLine("1 to column letter: " + excelColumnLetter1); // A

// convert integer to Excel Column Letter like 1 to G
string excelColumnLetter7 = ExcelLabs.ColumnIndexToColumnLetter(7);
Console.WriteLine("7 to column letter: " + excelColumnLetter7); // G

Console.WriteLine("Done. Check the path now to see the Excel file.");
Console.ReadLine();