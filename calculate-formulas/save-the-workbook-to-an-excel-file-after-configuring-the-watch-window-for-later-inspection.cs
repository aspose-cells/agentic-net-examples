// Title: Create a workbook, add a CellWatch, and save as XLSX using Aspose.Cells for .NET (C#)
// Common Searches: how to use Aspose.Cells CellWatches to monitor a cell and export to XLSX in C# | C# example for adding a watch to cell B2 and saving the workbook with Aspose.Cells | Aspose.Cells .NET save workbook after configuring watch window for debugging | sample code that creates a worksheet, adds a CellWatch, and writes to an .xlsx file | using Aspose.Cells to add a cell watch and generate Excel file in a console application
// Tags: CellWatches API usage Aspose.Cells C# | configure CellWatch on worksheet Aspose.Cells | save workbook as XLSX Aspose.Cells | watch window debugging Excel Aspose.Cells | console app workbook creation Aspose.Cells

using System;
using Aspose.Cells;

namespace WatchWindowDemo
{
    // The example creates a new Workbook, renames the first worksheet, writes "Sample Data" to cell B2, adds a CellWatch for that cell, prints watch details to the console, and then saves the workbook as "WatchWindowDemo.xlsx" in XLSX format, handling any exceptions that may occur.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DemoSheet";

                // Add sample data to cell B2
                sheet.Cells["B2"].PutValue("Sample Data");

                // Add a watch for cell B2
                int watchIndex = sheet.CellWatches.Add("B2");
                CellWatch watch = sheet.CellWatches[watchIndex];

                // Display watch information
                Console.WriteLine($"Watch added - Index: {watchIndex}");
                Console.WriteLine($"Cell Name: {watch.CellName}");
                Console.WriteLine($"Row: {watch.Row}, Column: {watch.Column}");

                // Save the workbook to an Excel file
                string outputFile = "WatchWindowDemo.xlsx";
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputFile}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An error occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
