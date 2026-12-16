// Title: Delete blank rows from every worksheet and export the workbook to PDF using Aspose.Cells for .NET (C#)
// Common Searches: C# code to remove empty rows from an Excel workbook with Aspose.Cells before PDF conversion | How to delete all blank rows in each sheet using Aspose.Cells and then save as PDF | Aspose.Cells .NET delete blank rows across worksheets and generate PDF output | Remove blank rows from Excel file programmatically in C# and export to PDF with Aspose.Cells | Iterate worksheets and delete rows where IsBlank is true using Aspose.Cells
// Tags: Aspose.Cells blank‑row removal C# | Excel worksheet row cleanup Aspose.Cells | Aspose.Cells PDF export after row deletion | C# iterate worksheets Aspose.Cells | row.IsBlank check Aspose.Cells

using System;
using Aspose.Cells;

// The program loads an Excel workbook, iterates through each worksheet, deletes rows flagged as blank by using Row.IsBlank while walking backwards from the last data row, and finally saves the compacted workbook as a PDF file.
class Program
{
    static void Main(string[] args)
    {
        // Input and output file paths (can be supplied via command‑line arguments)
        string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
        string outputPath = args.Length > 1 ? args[1] : "output.pdf";

        if (!System.IO.File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file not found – {inputPath}");
            return;
        }

        try
        {
            // Load the workbook from the specified file
            Workbook workbook = new Workbook(inputPath);

            // Iterate through each worksheet in the workbook
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;

                // Determine the last row that contains data (zero‑based index)
                int lastDataRow = cells.MaxDataRow;

                // Walk backwards so that row deletions do not affect the loop index
                for (int rowIndex = lastDataRow; rowIndex >= 0; rowIndex--)
                {
                    Row row = cells.Rows[rowIndex];

                    // Row.IsBlank indicates whether the row has any data
                    if (row.IsBlank)
                    {
                        cells.DeleteRow(rowIndex);
                    }
                }
            }

            // Save the compacted workbook as a PDF file
            workbook.Save(outputPath, SaveFormat.Pdf);
            Console.WriteLine($"Successfully saved PDF to: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Exception occurred: {ex.Message}");
        }
    }
}
