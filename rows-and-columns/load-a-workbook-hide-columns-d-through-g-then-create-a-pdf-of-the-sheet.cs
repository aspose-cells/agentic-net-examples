// Title: Hide columns D through G in an Excel worksheet and export the sheet to PDF using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells hide columns D to G before saving workbook as PDF | How to hide multiple columns in Excel with Aspose.Cells and generate a PDF file | Aspose.Cells hide specific column range and export to single-page PDF in .NET | Export Excel sheet to PDF while keeping columns D‑G hidden using Aspose.Cells | Programmatically hide columns in Aspose.Cells and create PDF output
// Tags: Aspose.Cells column hiding API | Aspose.Cells PDF conversion settings | OnePagePerSheet option Aspose.Cells | Excel worksheet column visibility .NET | C# column range hiding Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfDemo
{
    // The example loads an Excel workbook, accesses the first worksheet, hides columns D through G using Cells.HideColumns(3, 4), optionally logs each column's hidden state, configures PdfSaveOptions with OnePagePerSheet enabled, and saves the workbook as a single‑page PDF, while handling missing files and runtime exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = "output.pdf";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the specified file
                Workbook workbook = new Workbook(inputPath);

                // Access the first worksheet (index 0)
                Worksheet worksheet = workbook.Worksheets[0];

                // Hide columns D (index 3) through G (index 6)
                // HideColumns takes the starting column index and the number of columns to hide
                worksheet.Cells.HideColumns(3, 4); // D,E,F,G

                // Optional: verify hidden state (for debugging)
                for (int col = 3; col <= 6; col++)
                {
                    string colName = CellsHelper.ColumnIndexToName(col);
                    Console.WriteLine($"Column {colName} hidden: {worksheet.Cells.IsColumnHidden(col)}");
                }

                // Prepare PDF save options (default options are sufficient for this task)
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true
                };

                // Save the workbook as a PDF file
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"PDF successfully created at \"{Path.GetFullPath(outputPath)}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
            }
        }
    }
}
