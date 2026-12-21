// Title: Convert an Excel workbook to PDF with 50% JPEG image quality using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set JPEG quality to 50 when saving workbook as PDF | How to reduce PDF image size during Excel to PDF conversion with Aspose.Cells | C# PdfSaveOptions SetImageResample example for 50% JPEG compression | Convert .xlsx to .pdf with low-quality JPEG images using Aspose.Cells | Aspose.Cells PDF export with custom image compression settings
// Tags: Aspose.Cells PdfSaveOptions image resample | Excel workbook to PDF with JPEG compression | C# configure JPEG quality Aspose.Cells | Workbook.Save PDF with custom image quality | Aspose.Cells PDF generation image compression

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsPdfConversion
{
    // The sample loads an Excel workbook (creating a simple one if missing), sets PdfSaveOptions to resample images with a JPEG quality of 50% via SetImageResample(0, 50), and saves the workbook as a PDF, demonstrating how to control image compression during conversion.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputFile = "input.xlsx";
            string outputFile = "output.pdf";

            try
            {
                // Ensure the input workbook exists; if not, create a simple sample workbook
                if (!File.Exists(inputFile))
                {
                    CreateSampleWorkbook(inputFile);
                    Console.WriteLine($"Sample workbook created at '{inputFile}'.");
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputFile);
                Console.WriteLine($"Workbook '{inputFile}' loaded successfully.");

                // Configure PDF save options with JPEG compression quality set to 50%
                PdfSaveOptions pdfOptions = new PdfSaveOptions();

                // Set image resampling: keep original PPI (0) and JPEG quality 50%
                // If you prefer a specific PPI, replace 0 with the desired value (e.g., 96).
                pdfOptions.SetImageResample(0, 50);

                // Save the workbook as PDF using the configured options
                workbook.Save(outputFile, pdfOptions);
                Console.WriteLine($"Workbook successfully converted to PDF with JPEG quality 50% at '{outputFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <param name="path">The file path where the workbook will be saved.</param>
        private static void CreateSampleWorkbook(string path)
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
                ws.Cells["B2"].PutValue(120);
                ws.Cells["C2"].PutValue(0.5);

                ws.Cells["A3"].PutValue("Banana");
                ws.Cells["B3"].PutValue(80);
                ws.Cells["C3"].PutValue(0.3);

                ws.Cells["A4"].PutValue("Orange");
                ws.Cells["B4"].PutValue(150);
                ws.Cells["C4"].PutValue(0.4);

                // Save the workbook
                wb.Save(path);
            }
            catch (Exception ex)
            {
                Console.WriteLine("Failed to create sample workbook:");
                Console.WriteLine(ex.Message);
                throw;
            }
        }
    }
}
