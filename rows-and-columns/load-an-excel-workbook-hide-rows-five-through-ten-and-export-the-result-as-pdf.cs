// Title: C# example: Hide rows 5‑10 in an Excel sheet and export the workbook to PDF with Aspose.Cells
// Common Searches: C# Aspose.Cells hide rows 5 to 10 before converting Excel to PDF | How to programmatically hide a range of rows in an Excel file using Aspose.Cells .NET | Export Excel workbook to PDF while keeping specific rows hidden with Aspose.Cells | Aspose.Cells hide row range and save as PDF in a console application | Hide rows 5‑10 in worksheet and generate PDF using Aspose.Cells for .NET
// Tags: worksheet.Cells.HideRow method | Aspose.Cells hide rows before PDF export | Excel to PDF conversion with hidden rows .NET | C# console application Aspose.Cells PDF generation | programmatic row visibility control Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace HideRowsAndExportPdf
{
    // The sample loads an Excel workbook (default "input.xlsx" or a path supplied via command line), accesses the first worksheet, hides rows 5 through 10 using Worksheet.Cells.HideRow, ensures the output directory exists, and saves the modified workbook as a PDF with the same base name, handling errors appropriately.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the input Excel file path.
            // If a path is supplied as a command‑line argument it will be used,
            // otherwise the program expects a file named "input.xlsx" in the same folder as the executable.
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";

            // Validate that the input file exists.
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: The input file \"{inputPath}\" does not exist.");
                Environment.Exit(1);
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Access the first worksheet (index 0). Adjust if a different sheet is required.
                Worksheet worksheet = workbook.Worksheets[0];

                // Hide rows 5 through 10 (zero‑based indices 4‑9).
                for (int rowIndex = 4; rowIndex <= 9; rowIndex++)
                {
                    // Hide the row using the Cells collection.
                    worksheet.Cells.HideRow(rowIndex);
                }

                // Define the output PDF file name.
                string outputPdfPath = Path.ChangeExtension(inputPath, ".pdf");

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(outputPdfPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as PDF.
                workbook.Save(outputPdfPath, SaveFormat.Pdf);

                Console.WriteLine($"Successfully saved PDF to \"{outputPdfPath}\" with rows 5‑10 hidden.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Environment.Exit(1);
            }
        }
    }
}
