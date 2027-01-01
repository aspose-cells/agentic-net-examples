// Title: C# example: Delete rows 30‑42, insert five rows, and save workbook as PDF with Aspose.Cells
// Common Searches: Aspose.Cells C# delete rows 30 to 42 and insert new rows | How to remove a range of rows and add rows before saving as PDF using Aspose.Cells .NET | C# code to delete specific rows, insert rows, and export Excel to PDF with Aspose.Cells | Aspose.Cells delete rows then convert workbook to PDF in C# | Insert rows at a specific index after deleting rows in Aspose.Cells for .NET
// Tags: delete rows Aspose.Cells | insert rows Aspose.Cells | export workbook to PDF Aspose.Cells | row range operations Aspose.Cells .NET | Excel to PDF after row manipulation Aspose.Cells

using System;
using Aspose.Cells;

// The program loads an Excel file, deletes rows 30 through 42 on the first worksheet, inserts five new rows at the same position, and then saves the updated workbook as a PDF file using Aspose.Cells for .NET.
class Program
{
    static void Main(string[] args)
    {
        // Paths – adjust as needed
        string inputPath = "input.xlsx";
        string outputPdf = "output.pdf";

        // Verify the input file exists
        if (!System.IO.File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
            return;
        }

        try
        {
            // Load the workbook from the specified file
            Workbook workbook = new Workbook(inputPath);

            // Work with the first worksheet (index 0)
            Worksheet sheet = workbook.Worksheets[0];

            // Delete rows 30‑42 (1‑based indexing)
            // Convert to zero‑based index for the API
            int startRowZeroBased = 30 - 1;          // 29
            int rowsToDelete = 42 - 30 + 1;          // 13
            sheet.Cells.DeleteRows(startRowZeroBased, rowsToDelete);
            Console.WriteLine($"Deleted rows {30} to {42}.");

            // Insert five new rows at the same position (before the current row 30)
            int rowsToInsert = 5;
            sheet.Cells.InsertRows(startRowZeroBased, rowsToInsert);
            Console.WriteLine($"Inserted {rowsToInsert} new rows at position {30}.");

            // Export the modified workbook to PDF
            workbook.Save(outputPdf, SaveFormat.Pdf);
            Console.WriteLine($"Workbook successfully saved as PDF to \"{outputPdf}\".");
        }
        catch (Exception ex)
        {
            // Report any unexpected errors
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
