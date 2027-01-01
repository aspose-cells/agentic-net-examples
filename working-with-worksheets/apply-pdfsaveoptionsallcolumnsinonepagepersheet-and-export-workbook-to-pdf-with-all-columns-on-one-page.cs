using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfExport
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath = args.Length > 0 ? args[0] : "Sample.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "Sample_AllColumnsOnePage.pdf";

            // Load or create a workbook
            Workbook workbook;
            if (File.Exists(inputPath))
            {
                try
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook: {ex.Message}");
                    return;
                }
            }
            else
            {
                // Create a sample workbook with enough columns to demonstrate the option
                workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Demo";

                // Populate 30 columns and 20 rows with sample data
                for (int row = 0; row < 20; row++)
                {
                    for (int col = 0; col < 30; col++)
                    {
                        sheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                    }
                }

                Console.WriteLine($"Input file \"{inputPath}\" not found. Created a sample workbook in memory.");
            }

            // Configure PDF save options
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Ensure all columns of each sheet fit on a single PDF page
                AllColumnsInOnePagePerSheet = true,

                // Optional: keep rows on multiple pages (default) or force one page per sheet
                // OnePagePerSheet = true,

                // Keep the original page orientation and size (you can adjust if needed)
                // PageSetup = workbook.Worksheets[0].PageSetup // not required, kept for reference
            };

            // Save the workbook as PDF
            try
            {
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine($"Workbook successfully saved as PDF with all columns on one page per sheet:");
                Console.WriteLine($"  Output file: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during PDF export: {ex.Message}");
            }
        }
    }
}