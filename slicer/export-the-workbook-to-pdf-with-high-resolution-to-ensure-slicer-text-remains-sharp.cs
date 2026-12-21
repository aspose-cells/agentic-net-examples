// Title: Export an Excel workbook to a high‑resolution PDF with Aspose.Cells for .NET to keep slicer text sharp
// Common Searches: Aspose.Cells C# export workbook to PDF with 300 DPI image resampling | How to preserve slicer label clarity when converting Excel to PDF using Aspose.Cells | Set OnePagePerSheet and high DPI in PdfSaveOptions for PDF export in .NET | C# code example for saving Excel as high‑resolution PDF with Aspose.Cells | Increase PDF image quality for Excel slicers with Aspose.Cells PDF options
// Tags: high‑resolution PDF export Aspose.Cells | PdfSaveOptions SetImageResample 300 DPI | preserve slicer text Aspose.Cells PDF | OnePagePerSheet option Aspose.Cells | C# Excel to PDF high DPI Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace ExportWorkbookToPdfHighResolution
{
    // The sample loads an existing Excel file (or creates one), configures PdfSaveOptions with OnePagePerSheet and a 300 DPI image resample at 100 % JPEG quality, and saves the workbook as a high‑resolution PDF, ensuring slicer text remains sharp.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input workbook and output PDF
            string inputPath = "sample.xlsx";
            string outputPath = "sample_highres.pdf";

            try
            {
                Workbook workbook;

                // Load existing workbook if it exists; otherwise create a sample workbook
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    workbook = CreateSampleWorkbook();
                    workbook.Save(inputPath);
                    Console.WriteLine($"Sample workbook created and saved to \"{inputPath}\".");
                }

                // Configure PDF save options for high‑resolution output
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Optional: keep each worksheet on a separate page
                    OnePagePerSheet = true
                };
                // Set image resampling to 300 DPI with high JPEG quality (100%)
                pdfOptions.SetImageResample(300, 100);

                // Save the workbook as PDF using the high‑resolution options
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine($"Workbook successfully exported to PDF with high resolution: \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the export process:");
                Console.WriteLine(ex.Message);
            }
        }

        private static Workbook CreateSampleWorkbook()
        {
            // Initialize a new workbook
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Name = "Data";

            // Populate sample data
            ws.Cells["A1"].PutValue("Category");
            ws.Cells["B1"].PutValue("Amount");
            ws.Cells["A2"].PutValue("Food");
            ws.Cells["B2"].PutValue(120);
            ws.Cells["A3"].PutValue("Transport");
            ws.Cells["B3"].PutValue(80);
            ws.Cells["A4"].PutValue("Utilities");
            ws.Cells["B4"].PutValue(150);
            ws.Cells["A5"].PutValue("Entertainment");
            ws.Cells["B5"].PutValue(70);

            // Auto‑fit columns for better appearance
            ws.AutoFitColumns();

            return wb;
        }
    }
}
