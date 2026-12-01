// Title: Create a PDF from an Excel workbook without gridlines using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# export Excel to PDF without showing gridlines | how to hide worksheet gridlines when saving as PDF with Aspose.Cells .NET | C# generate PDF from workbook with gridlines disabled using Aspose.Cells | remove solid gridlines in PDF output from Excel using Aspose.Cells API | set IsGridlinesVisible false before PDF conversion Aspose.Cells C#
// Tags: Aspose.Cells PDF export hide gridlines | C# workbook to PDF without gridlines | PdfSaveOptions default gridline settings Aspose.Cells | Worksheet IsGridlinesVisible false Aspose.Cells | generate grid‑free PDF Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfGridlinesDemo
{
    // The example loads an Excel workbook, disables gridlines on each worksheet by setting IsGridlinesVisible to false, and then saves the workbook as a PDF using Aspose.Cells' PdfSaveOptions, producing a PDF that contains no visible gridlines.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath;
            string outputPath;

            if (args.Length >= 2)
            {
                inputPath = args[0];
                outputPath = args[1];
            }
            else
            {
                // Use a temporary workbook if no input file is supplied
                inputPath = Path.Combine(Path.GetTempPath(), "SampleWorkbook.xlsx");
                outputPath = Path.Combine(Directory.GetCurrentDirectory(), "GridFreeOutput.pdf");
                CreateSampleWorkbook(inputPath);
                Console.WriteLine($"No arguments supplied. Created sample workbook at '{inputPath}'.");
                Console.WriteLine($"PDF will be saved to '{outputPath}'.");
            }

            // Ensure the input file exists before loading
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file '{inputPath}' does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Hide gridlines in all worksheets (affects PDF rendering)
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    ws.IsGridlinesVisible = false;
                }

                // Configure PDF save options (no special gridline settings needed)
                PdfSaveOptions pdfOptions = new PdfSaveOptions();

                // Save the workbook as PDF
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine("PDF saved successfully without gridlines.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="filePath">Full path where the workbook will be saved.</param>
        private static void CreateSampleWorkbook(string filePath)
        {
            try
            {
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];

                // Populate some sample data
                ws.Cells["A1"].PutValue("Product");
                ws.Cells["B1"].PutValue("Quantity");
                ws.Cells["C1"].PutValue("Price");

                ws.Cells["A2"].PutValue("Apple");
                ws.Cells["B2"].PutValue(10);
                ws.Cells["C2"].PutValue(0.5);

                ws.Cells["A3"].PutValue("Banana");
                ws.Cells["B3"].PutValue(5);
                ws.Cells["C3"].PutValue(0.3);

                ws.Cells["A4"].PutValue("Total");
                ws.Cells["C4"].Formula = "=SUM(C2:C3)";

                // Auto‑fit columns for better appearance
                ws.AutoFitColumns();

                // Save the workbook
                wb.Save(filePath, SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to create sample workbook: {ex.Message}");
            }
        }
    }
}
