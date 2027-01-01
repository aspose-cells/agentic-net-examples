// Title: C# Example: Unhide Column B, Set Width to 50 Points, and Export Worksheet to PDF using Aspose.Cells
// Common Searches: how to unhide a hidden column and set its width with Aspose.Cells before saving as PDF in C# | Aspose.Cells set column width in points and export Excel worksheet to PDF | C# code to change column B width to 50 points and generate PDF with Aspose.Cells | using PdfSaveOptions OnePagePerSheet with Aspose.Cells to export a single worksheet | Aspose.Cells .NET load workbook, modify column, and save as PDF
// Tags: Aspose.Cells column width adjustment points | Aspose.Cells column unhide operation | Aspose.Cells worksheet PDF conversion | PdfSaveOptions OnePagePerSheet configuration | Aspose.Cells load Excel workbook .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsColumnUnhideToPdf
{
    // The sample loads an Excel file, unhides column B by setting its width to 50 points, and saves the first worksheet as a PDF using Aspose.Cells with OnePagePerSheet enabled.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths.
            // You can modify these paths or pass them as command‑line arguments.
            string inputFilePath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputFilePath = args.Length > 1 ? args[1] : "output.pdf";

            try
            {
                // Verify that the input file exists.
                if (!File.Exists(inputFilePath))
                {
                    Console.Error.WriteLine($"Error: Input file \"{inputFilePath}\" does not exist.");
                    return;
                }

                // Load the workbook from the specified Excel file.
                Workbook workbook = new Workbook(inputFilePath);

                // Access the first worksheet (index 0). Adjust if you need a different sheet.
                Worksheet worksheet = workbook.Worksheets[0];

                // Column B has a zero‑based index of 1.
                int columnBIndex = 1;

                // Set the width of column B to 50 points (character width approximation).
                // Setting a positive width automatically unhides the column.
                worksheet.Cells.SetColumnWidth(columnBIndex, 50);

                // Prepare PDF save options (optional – you can customize further if needed).
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Example option: one page per worksheet.
                    OnePagePerSheet = true
                };

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(outputFilePath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as a PDF using the specified options.
                workbook.Save(outputFilePath, pdfOptions);

                Console.WriteLine($"Successfully exported \"{inputFilePath}\" to PDF as \"{outputFilePath}\".");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors.
                Console.Error.WriteLine("An error occurred during processing:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
