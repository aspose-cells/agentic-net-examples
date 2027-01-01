// Title: C# code to auto‑fit every row from the first to the maximum row in an Aspose.Cells worksheet
// Common Searches: c# aspocells autofitrows all rows from first to maxrow | how to use workbook.settings.maxrow with autofitrows in aspocells | auto adjust row height for entire worksheet using aspocells c# example | aspocells autofitrows range 0 to maxrow c# tutorial
// Tags: AutoFitRows range entire worksheet C# | Aspose.Cells MaxRow property usage | programmatic row height adjustment Xlsx | C# workbook settings for row count | auto fit rows based on cell content Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The sample creates a workbook, fills cells with varied text, retrieves the maximum supported row index via workbook.Settings.MaxRow, calls sheet.AutoFitRows(0, maxRow) to auto‑adjust the height of all rows containing data, and saves the file as an XLSX document.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (default format is XLSX)
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Populate sample data with varying content to demonstrate row height changes
            sheet.Cells["A1"].PutValue("Short text");
            sheet.Cells["A2"].PutValue("This is a longer line of text that should cause the row to increase in height.");
            sheet.Cells["A3"].PutValue("Line with\nmultiple\nline breaks");
            sheet.Cells["A4"].PutValue("Another short line");

            // Add additional rows to have a more realistic range
            for (int i = 5; i < 20; i++)
            {
                sheet.Cells[i, 0].PutValue($"Row {i} with some text to test AutoFitRows.");
            }

            // Retrieve the maximum row index supported by the workbook format (zero‑based)
            int maxRow = workbook.Settings.MaxRow;

            // Auto‑fit all rows from the first row (0) to the maximum row
            // This will adjust the height of every row that contains data
            sheet.AutoFitRows(0, maxRow);

            // Determine an output path (current directory)
            string outputPath = Path.Combine(Environment.CurrentDirectory, "AutoFitRowsAllRows.xlsx");

            // Save the workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook successfully saved to: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred while processing the workbook:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
