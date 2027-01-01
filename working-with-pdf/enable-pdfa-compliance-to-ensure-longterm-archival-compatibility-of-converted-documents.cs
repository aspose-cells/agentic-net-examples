using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace PdfAComplianceDemo
{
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
                // If no arguments are supplied, create a sample workbook in memory
                inputPath = Path.Combine(Path.GetTempPath(), "SampleWorkbook.xlsx");
                outputPath = Path.Combine(Path.GetTempPath(), "SampleWorkbook_PDF_A.pdf");
                CreateSampleWorkbook(inputPath);
                Console.WriteLine($"No arguments supplied. Created sample workbook at: {inputPath}");
                Console.WriteLine($"Output PDF will be saved to: {outputPath}");
            }

            try
            {
                // Verify that the input file exists
                if (!File.Exists(inputPath))
                {
                    Console.Error.WriteLine($"Error: Input file not found: {inputPath}");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Configure PDF save options for PDF/A compliance
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Set PDF/A-1b compliance (long‑term archival)
                    Compliance = PdfCompliance.PdfA1b,

                    // Optional: one page per worksheet improves readability for multi‑sheet workbooks
                    OnePagePerSheet = true,

                    // Optional: embed standard Windows fonts (required for PDF/A)
                    EmbedStandardWindowsFonts = true,

                    // Optional: export document structure for better accessibility
                    ExportDocumentStructure = true
                };

                // Save the workbook as PDF/A
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Successfully saved PDF/A file to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during conversion:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a simple workbook with a few rows of data for demonstration purposes.
        /// </summary>
        /// <param name="filePath">Full path where the workbook will be saved.</param>
        private static void CreateSampleWorkbook(string filePath)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            // Header
            cells["A1"].PutValue("Product");
            cells["B1"].PutValue("Quantity");
            cells["C1"].PutValue("Unit Price");
            cells["D1"].PutValue("Total");

            // Sample rows
            cells["A2"].PutValue("Apple");
            cells["B2"].PutValue(120);
            cells["C2"].PutValue(0.5);
            cells["D2"].Formula = "=B2*C2";

            cells["A3"].PutValue("Banana");
            cells["B3"].PutValue(80);
            cells["C3"].PutValue(0.3);
            cells["D3"].Formula = "=B3*C3";

            cells["A4"].PutValue("Cherry");
            cells["B4"].PutValue(150);
            cells["C4"].PutValue(0.8);
            cells["D4"].Formula = "=B4*C4";

            // Grand total
            cells["C5"].PutValue("Grand Total:");
            cells["D5"].Formula = "=SUM(D2:D4)";

            // Calculate formulas so that values are stored
            wb.CalculateFormula();

            // Save the workbook
            wb.Save(filePath, SaveFormat.Xlsx);
        }
    }
}