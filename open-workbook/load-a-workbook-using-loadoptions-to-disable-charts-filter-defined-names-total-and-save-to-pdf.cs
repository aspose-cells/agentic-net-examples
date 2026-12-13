// Title: Load an Excel workbook, remove all charts, and export to PDF with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells load workbook without charts and export to PDF | How to delete all charts from an Excel file before PDF conversion using Aspose.Cells | Aspose.Cells PdfSaveOptions example for removing charts in .NET | Performance tip: skip chart loading when converting Excel to PDF with Aspose.Cells C# | Programmatically clear charts on every worksheet prior to PDF export in Aspose.Cells
// Tags: Aspose.Cells chart removal C# | Excel to PDF conversion without charts | PdfSaveOptions usage Aspose.Cells | clear worksheet charts programmatically | optimize Aspose.Cells load performance

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsLoadAndPdfExport
{
    // The sample loads an Excel workbook with Aspose.Cells, iterates through each worksheet to clear all chart objects, and then saves the workbook as a PDF using PdfSaveOptions, while reporting worksheet and chart counts for verification.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed or pass via command‑line arguments
            string inputPath = "input.xlsx";
            string outputPath = "output.pdf";

            // Verify input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook with default options.
                // Charts will be removed after loading to avoid loading overhead.
                Workbook workbook = new Workbook(inputPath);

                // Remove all charts to emulate loading without charts.
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    ws.Charts.Clear();
                }

                // Optional: verify that charts are not present.
                Console.WriteLine($"Worksheets loaded: {workbook.Worksheets.Count}");
                Console.WriteLine($"Charts after removal: {CountCharts(workbook)}");

                // Save the workbook as PDF.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Example customizations (optional):
                    // OnePagePerSheet = true,
                    // Compliance = PdfCompliance.PdfA1b
                };

                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine($"Workbook successfully saved as PDF to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        // Helper to count charts across all worksheets.
        private static int CountCharts(Workbook wb)
        {
            int count = 0;
            foreach (Worksheet ws in wb.Worksheets)
            {
                count += ws.Charts.Count;
            }
            return count;
        }
    }
}
