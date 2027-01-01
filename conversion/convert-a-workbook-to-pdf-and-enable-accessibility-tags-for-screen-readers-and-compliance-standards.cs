// Title: Convert an Excel workbook to PDF/A‑1b with tagged PDF for screen‑reader accessibility using Aspose.Cells for .NET
// Common Searches: how to generate PDF/A‑1b from Excel with accessibility tags using Aspose.Cells C# | Aspose.Cells C# export Excel to tagged PDF for screen readers | set PdfSaveOptions ExportDocumentStructure true in Aspose.Cells | enable PDF/A‑1b compliance when saving workbook to PDF with Aspose.Cells .NET | embed Windows fonts in PDF/A output using Aspose.Cells C#
// Tags: Aspose.Cells PDF tagging settings | ExportDocumentStructure option usage | embed standard Windows fonts PDF | PdfSaveOptions accessibility configuration | Excel to accessible PDF with Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace WorkbookToPdfWithAccessibility
{
    // The example loads an Excel workbook, configures PdfSaveOptions for PDF/A‑1b compliance, enables ExportDocumentStructure to add accessibility tags, embeds standard Windows fonts, and saves the file as a tagged PDF suitable for screen readers. It also creates a sample workbook if the input file is missing.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input Excel workbook and output PDF file
            string inputPath = "input.xlsx";
            string outputPath = "output.pdf";

            // Ensure the input workbook exists; if not, create a sample workbook
            if (!File.Exists(inputPath))
            {
                CreateSampleWorkbook(inputPath);
                Console.WriteLine($"Sample workbook created at '{inputPath}'.");
            }

            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Configure PDF save options for accessibility and compliance
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Set PDF/A-1b compliance (you can use PdfA1a for full tagging)
                Compliance = PdfCompliance.PdfA1b,

                // Export document structure (tags) for screen readers
                ExportDocumentStructure = true,

                // Optional: embed standard Windows fonts (helps with PDF/A compliance)
                EmbedStandardWindowsFonts = true,

                // Optional: export custom document properties in the Info dictionary
                CustomPropertiesExport = PdfCustomPropertiesExport.Standard
            };

            // Save the workbook as PDF with the configured options
            workbook.Save(outputPath, pdfOptions);

            Console.WriteLine($"Workbook successfully converted to PDF with accessibility tags at '{outputPath}'.");
        }

        /// <param name="filePath">The file path where the workbook will be saved.</param>
        private static void CreateSampleWorkbook(string filePath)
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

            ws.Cells["A3"].PutValue("Orange");
            ws.Cells["B3"].PutValue(8);
            ws.Cells["C3"].PutValue(0.6);

            // Add a total row with a formula
            ws.Cells["A4"].PutValue("Total");
            ws.Cells["B4"].Formula = "=SUM(B2:B3)";
            ws.Cells["C4"].Formula = "=SUMPRODUCT(B2:B3,C2:C3)";

            // Calculate formulas so that values are stored before PDF conversion
            wb.CalculateFormula();

            // Save the sample workbook
            wb.Save(filePath, SaveFormat.Xlsx);
        }
    }
}
