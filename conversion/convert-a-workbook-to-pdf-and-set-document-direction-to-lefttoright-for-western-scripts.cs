// Title: Convert an Excel workbook to PDF with left‑to‑right orientation using Aspose.Cells for .NET
// Common Searches: how to disable right‑to‑left display in Aspose.Cells before saving workbook as PDF in C# | Aspose.Cells C# convert .xlsx to PDF with PdfA1b compliance and left‑to‑right layout | set DisplayRightToLeft false for all worksheets when exporting Excel to PDF using Aspose.Cells | C# example for saving Excel workbook to PDF with one page per sheet disabled in Aspose.Cells | Aspose.Cells PDF conversion preserving western script direction in .NET
// Tags: Aspose.Cells PDF conversion left-to-right orientation | Workbook.Save PDF with PdfSaveOptions | DisplayRightToLeft false worksheet setting | PdfA1b compliance Aspose.Cells | OnePagePerSheet false option

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace WorkbookToPdf
{
    // The sample loads an existing Excel file or creates a new workbook, disables the right‑to‑left display on each worksheet to enforce left‑to‑right orientation, configures PdfSaveOptions with PdfA1b compliance and disables one‑page‑per‑sheet, then saves the workbook as a PDF using Aspose.Cells for .NET.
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

                // Load existing workbook if it exists, otherwise create a sample workbook
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "Sample";

                    // Populate some sample data
                    sheet.Cells["A1"].PutValue("Aspose.Cells PDF Conversion Demo");
                    sheet.Cells["A2"].PutValue(DateTime.Now);
                    sheet.Cells["B1"].PutValue("Value");
                    sheet.Cells["B2"].PutValue(12345);
                }

                // Ensure the document direction is left‑to‑right (Western scripts)
                // This is done by disabling the DisplayRightToLeft flag on each worksheet.
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    ws.DisplayRightToLeft = false;
                }

                // Optional: configure PDF save options if needed
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Example settings – adjust as required
                    Compliance = PdfCompliance.PdfA1b,
                    OnePagePerSheet = false
                };

                // Save the workbook as PDF
                Console.WriteLine($"Saving workbook as PDF to \"{outputPath}\"...");
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine("Conversion completed successfully.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during conversion:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                Environment.Exit(1);
            }
        }
    }
}
