// Title: Create a PDF/A‑1b compliant PDF from an Excel workbook with Aspose.Cells in C#
// Common Searches: C# code to save an Excel workbook as PDF/A‑1b using Aspose.Cells | Aspose.Cells PdfSaveOptions set compliance to PdfA1b example | How to export each worksheet to a separate page in PDF/A with Aspose.Cells | Enable document structure embedding for PDF/A output in Aspose.Cells C# | Convert Excel to PDF/A‑1b for long‑term archival with Aspose.Cells library | Command line arguments for source Excel and output PDF/A file in Aspose.Cells sample
// Tags: Aspose.Cells PdfSaveOptions PdfA1b compliance | C# Excel to PDF/A conversion | one page per worksheet PDF export Aspose | embed document structure PDF/A Aspose.Cells | archival PDF/A‑1b generation from Excel | sample workbook creation Aspose.Cells C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfAConversion
{
    // The example loads an existing Excel file or builds a sample workbook, configures PdfSaveOptions with PdfA1b compliance, enables one page per sheet and document structure embedding, and saves the workbook as a PDF/A‑1b file for long‑term archival compatibility.
    class Program
    {
        /// <param name="args">
        /// args[0] (optional) – full path to the source Excel file.
        /// args[1] (optional) – full path for the output PDF file.
        /// </param>
        static void Main(string[] args)
        {
            try
            {
                // Determine source workbook path
                string sourcePath = null;
                if (args.Length > 0 && File.Exists(args[0]))
                {
                    sourcePath = args[0];
                    Console.WriteLine($"Loading workbook from: {sourcePath}");
                }
                else
                {
                    Console.WriteLine("No valid input file supplied. A sample workbook will be created.");
                }

                // Load or create workbook
                Workbook workbook;
                if (!string.IsNullOrEmpty(sourcePath))
                {
                    workbook = new Workbook(sourcePath);
                }
                else
                {
                    workbook = CreateSampleWorkbook();
                }

                // Prepare PDF/A‑1b save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // PDF/A‑1b compliance ensures long‑term archival compatibility
                    Compliance = PdfCompliance.PdfA1b,

                    // Optional: one page per worksheet improves readability for multi‑sheet workbooks
                    OnePagePerSheet = true,

                    // Optional: embed document structure for better accessibility (allowed in PDF/A)
                    ExportDocumentStructure = true
                };

                // Determine output path
                string outputPath;
                if (args.Length > 1)
                {
                    outputPath = args[1];
                }
                else
                {
                    string baseName = sourcePath != null
                        ? Path.GetFileNameWithoutExtension(sourcePath)
                        : "SampleWorkbook";
                    outputPath = Path.Combine(Directory.GetCurrentDirectory(), $"{baseName}_PDF_A.pdf");
                }

                // Save the workbook as PDF/A
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine($"Workbook successfully saved as PDF/A‑1b to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during conversion:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a simple workbook with a few rows of data.
        /// This method is used when no input file is provided.
        /// </summary>
        /// <returns>A populated Workbook instance.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Name = "Products";

            // Header
            ws.Cells["A1"].PutValue("Product");
            ws.Cells["B1"].PutValue("Quantity");
            ws.Cells["C1"].PutValue("Unit Price");
            ws.Cells["D1"].PutValue("Total");

            // Sample rows
            ws.Cells["A2"].PutValue("Apple");
            ws.Cells["B2"].PutValue(120);
            ws.Cells["C2"].PutValue(0.5);
            ws.Cells["D2"].Formula = "=B2*C2";

            ws.Cells["A3"].PutValue("Banana");
            ws.Cells["B3"].PutValue(80);
            ws.Cells["C3"].PutValue(0.3);
            ws.Cells["D3"].Formula = "=B3*C3";

            ws.Cells["A4"].PutValue("Orange");
            ws.Cells["B4"].PutValue(150);
            ws.Cells["C4"].PutValue(0.4);
            ws.Cells["D4"].Formula = "=B4*C4";

            // Grand total
            ws.Cells["C5"].PutValue("Grand Total:");
            ws.Cells["D5"].Formula = "=SUM(D2:D4)";

            // Calculate formulas so that values are stored in the file
            wb.CalculateFormula();

            return wb;
        }
    }
}
