// Title: C# – Delete column Z, hide rows 50‑55, and save worksheet as PDF with Aspose.Cells
// Common Searches: Aspose.Cells C# delete a specific column and hide a range of rows before exporting to PDF | How to remove column Z and hide rows 50 to 55 in an Excel file using Aspose.Cells for .NET | C# code to hide rows 50‑55 and delete column Z then convert workbook to PDF with Aspose.Cells | Aspose.Cells example for deleting column by index and hiding rows prior to PDF conversion | Saving modified Excel worksheet as PDF after column removal and row hiding in C#
// Tags: delete column by index Aspose.Cells C# | hide specific rows Aspose.Cells | convert worksheet to PDF Aspose.Cells | pre‑export worksheet modifications Aspose.Cells | remove column Z Aspose.Cells | row 50‑55 hide Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsPdfExport
{
    // The sample loads an Excel workbook, deletes column Z (index 25) if present, hides rows 50 through 55, ensures the output folder exists, and saves the result as a PDF using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.pdf";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Work with the first worksheet (index 0)
                Worksheet worksheet = workbook.Worksheets[0];

                // Delete column Z (zero‑based index 25)
                const int columnZIndex = 25; // Column A = 0, B = 1, ..., Z = 25
                if (columnZIndex < worksheet.Cells.MaxColumn + 1)
                {
                    worksheet.Cells.DeleteColumn(columnZIndex);
                    Console.WriteLine("Column Z deleted successfully.");
                }
                else
                {
                    Console.WriteLine("Warning: Column Z does not exist in the worksheet; skipping deletion.");
                }

                // Hide rows 50 to 55 (zero‑based indices 49 to 54)
                const int startRow = 49; // Row 50
                const int endRow = 54;   // Row 55
                for (int rowIndex = startRow; rowIndex <= endRow; rowIndex++)
                {
                    if (rowIndex <= worksheet.Cells.MaxRow)
                    {
                        // Use Cells.Rows collection to access the row
                        worksheet.Cells.Rows[rowIndex].IsHidden = true;
                    }
                    else
                    {
                        Console.WriteLine($"Warning: Row {rowIndex + 1} is beyond the used range; cannot hide.");
                    }
                }
                Console.WriteLine("Rows 50‑55 hidden successfully.");

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the modified workbook as PDF
                workbook.Save(outputPath, SaveFormat.Pdf);
                Console.WriteLine($"PDF file saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during processing:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
