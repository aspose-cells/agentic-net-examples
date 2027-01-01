// Title: Convert an Excel workbook to PDF with French language metadata using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set PDF document language to French before saving | Convert Excel file to PDF with one page per sheet using PdfSaveOptions in .NET | How to apply BuiltInDocumentProperties language setting in an Aspose.Cells workbook | Create a sample Excel workbook and export to PDF with French locale using Aspose.Cells | C# code to generate multilingual PDF from Excel with Aspose.Cells
// Tags: Aspose.Cells set BuiltInDocumentProperties.Language | PdfSaveOptions OnePagePerSheet configuration | Excel to PDF conversion with French locale | Create sample workbook programmatically Aspose.Cells | Multilingual PDF generation using Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfConversion
{
    // The example loads an existing Excel file or creates a sample workbook, sets the workbook's BuiltInDocumentProperties.Language to "fr-FR", configures PdfSaveOptions to place each worksheet on a separate PDF page, ensures the output directory exists, and saves the workbook as a PDF file.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.pdf";

            try
            {
                Workbook workbook;

                // Load existing workbook if it exists; otherwise create a sample workbook
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");
                    workbook = CreateSampleWorkbook();
                }

                // Set the document language to French (e.g., fr-FR) via built‑in properties
                workbook.BuiltInDocumentProperties.Language = "fr-FR";

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // One page per sheet
                    OnePagePerSheet = true
                };

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as PDF using the configured options
                Console.WriteLine($"Saving workbook as PDF to \"{outputPath}\" with French language setting...");
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine("PDF conversion completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the conversion process:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <returns>A Workbook instance populated with sample data.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate some sample data
            ws.Cells["A1"].PutValue("Produit"); // French for "Product"
            ws.Cells["B1"].PutValue("Prix");    // French for "Price"
            ws.Cells["A2"].PutValue("Stylo");  // "Pen"
            ws.Cells["B2"].PutValue(1.99);
            ws.Cells["A3"].PutValue("Cahier"); // "Notebook"
            ws.Cells["B3"].PutValue(3.49);

            // Add a total formula
            ws.Cells["A4"].PutValue("Total");
            ws.Cells["B4"].Formula = "SUM(B2:B3)";

            // Calculate formulas so the total is evaluated
            wb.CalculateFormula();

            return wb;
        }
    }
}
