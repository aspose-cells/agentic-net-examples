// Title: Convert an Excel workbook to a high‑resolution PDF with PDF/A‑1b compliance using Aspose.Cells for .NET
// Common Searches: C# code to export an .xlsx file to a 300 DPI PDF with Aspose.Cells | How to set PDF/A‑1b compliance and one page per sheet in Aspose.Cells PDF export | Aspose.Cells PdfSaveOptions image resample DPI and JPEG quality example | Saving Excel workbook as high quality PDF in .NET using Aspose.Cells | Configure Aspose.Cells PDF export for archival PDF/A‑1b format
// Tags: high‑resolution PDF export Aspose.Cells | PdfSaveOptions image resample DPI | PDF/A‑1b compliance Aspose.Cells | one‑page‑per‑sheet PDF option | JPEG quality setting Aspose.Cells | Excel to PDF conversion .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The sample checks for an input.xlsx file, creates one if missing, loads the workbook, configures PdfSaveOptions with OnePagePerSheet, PDF/A‑1b compliance, and image resampling set to 300 DPI and 100 % JPEG quality, then saves the workbook as a high‑resolution PDF named output.pdf.
class Program
{
    static void Main(string[] args)
    {
        // Paths for input and output files
        string inputPath = "input.xlsx";
        string outputPath = "output.pdf";

        try
        {
            // ------------------------------------------------------------
            // Ensure the input workbook exists.
            // If it does not, create a simple workbook to demonstrate.
            // ------------------------------------------------------------
            if (!File.Exists(inputPath))
            {
                Workbook sampleWorkbook = new Workbook();
                Worksheet sheet = sampleWorkbook.Worksheets[0];
                sheet.Name = "DemoSheet";

                // Populate some data
                sheet.Cells["A1"].PutValue("High Resolution PDF Export Demo");
                sheet.Cells["A2"].PutValue(DateTime.Now);
                sheet.Cells["B1"].PutValue(12345);
                sheet.Cells["B2"].PutValue(67890);

                // Save the sample workbook so it can be re‑opened later
                sampleWorkbook.Save(inputPath, SaveFormat.Xlsx);
                sampleWorkbook.Dispose();

                Console.WriteLine($"Sample workbook created at \"{inputPath}\".");
            }

            // ------------------------------------------------------------
            // Load the workbook that will be converted to PDF.
            // ------------------------------------------------------------
            Workbook workbook = new Workbook(inputPath);

            // ------------------------------------------------------------
            // Configure PDF save options for high‑resolution output.
            // ------------------------------------------------------------
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Optional: place each worksheet on a separate PDF page.
                OnePagePerSheet = true,

                // Optional: enforce PDF/A‑1b compliance (useful for archiving).
                // Comment out if not required.
                Compliance = PdfCompliance.PdfA1b
            };

            // Set image resampling to achieve high‑resolution images in the PDF.
            // Desired DPI = 300, JPEG quality = 100 (maximum).
            pdfOptions.SetImageResample(300, 100);

            // ------------------------------------------------------------
            // Save the workbook as a PDF file using the configured options.
            // ------------------------------------------------------------
            workbook.Save(outputPath, pdfOptions);
            Console.WriteLine($"Workbook successfully saved as high‑resolution PDF to \"{outputPath}\".");

            // Clean up resources.
            workbook.Dispose();
        }
        catch (Exception ex)
        {
            // Report any errors that occur during processing.
            Console.Error.WriteLine("An error occurred:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
