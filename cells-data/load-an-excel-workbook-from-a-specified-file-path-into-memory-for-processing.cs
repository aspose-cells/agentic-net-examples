using System;
using Aspose.Cells;

class ExcelProcessor
{
    static void Main()
    {
        // Specify the full path to the Excel file you want to load.
        string filePath = @"C:\Data\SampleWorkbook.xlsx";

        // Load the workbook into memory.
        // The Workbook constructor that takes a file path reads the file and creates an in‑memory representation.
        Workbook workbook = new Workbook(filePath);

        // At this point you can work with the workbook (e.g., read worksheets, cells, etc.).
        // Example: Access the first worksheet.
        Worksheet sheet = workbook.Worksheets[0];
        Console.WriteLine("Loaded worksheet name: " + sheet.Name);
    }
}