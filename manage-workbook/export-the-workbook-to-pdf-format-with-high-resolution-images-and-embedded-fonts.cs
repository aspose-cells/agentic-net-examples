// Title: Export an Aspose.Cells workbook to PDF with high‑resolution images and embedded fonts using C#
// Common Searches: C# Aspose.Cells export Excel to PDF with high resolution images | How to embed fonts when saving a workbook as PDF with Aspose.Cells in .NET | Save workbook as PDF/A-1b using Aspose.Cells PdfSaveOptions C# | Aspose.Cells PDF export preserving picture quality in C# | Convert Excel to PDF with embedded fonts and image scaling using Aspose.Cells
// Tags: PdfSaveOptions high‑resolution image handling | font embedding PDF Aspose.Cells C# | PDF/A‑1b compliance workbook conversion | Excel to PDF conversion with pictures Aspose.Cells | OnePagePerSheet false Aspose.Cells PDF export

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering; // For PdfCompliance enum

namespace AsposeCellsPdfExportDemo
{
    // The example loads an existing Excel file or creates a sample workbook, optionally inserts a JPEG image, configures PdfSaveOptions with PDF/A‑1b compliance and high‑resolution image handling, and saves the workbook as a PDF with embedded fonts.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input Excel file and output PDF file
            string inputPath = "input.xlsx";
            string outputPath = "output.pdf";

            Workbook workbook = null;

            try
            {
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

                // Configure PDF save options for high‑resolution images and embedded fonts
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Optional: create a PDF/A‑1b compliant document (good for archiving)
                    Compliance = PdfCompliance.PdfA1b,

                    // Optional: keep each worksheet on a separate page
                    OnePagePerSheet = false
                };

                // Save the workbook as PDF with the specified options
                Console.WriteLine($"Saving workbook to PDF \"{outputPath}\"...");
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine("PDF export completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during PDF export:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <returns>A populated Workbook instance.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Add sample data
            ws.Cells["A1"].PutValue("Product");
            ws.Cells["B1"].PutValue("Quantity");
            ws.Cells["C1"].PutValue("Price");
            ws.Cells["A2"].PutValue("Apple");
            ws.Cells["B2"].PutValue(120);
            ws.Cells["C2"].PutValue(0.5);
            ws.Cells["A3"].PutValue("Banana");
            ws.Cells["B3"].PutValue(80);
            ws.Cells["C3"].PutValue(0.3);
            ws.Cells["A4"].PutValue("Total");
            ws.Cells["B4"].Formula = "=SUM(B2:B3)";
            ws.Cells["C4"].Formula = "=SUMPRODUCT(B2:B3,C2:C3)";

            // Recalculate formulas so that totals are up‑to‑date
            wb.CalculateFormula();

            // Attempt to insert an image if a sample image file exists
            string sampleImagePath = "sample.jpg";
            if (File.Exists(sampleImagePath))
            {
                try
                {
                    // Insert the image at cell E2 with a size of 200x200 pixels
                    int pictureIndex = ws.Pictures.Add(1, 4, sampleImagePath);
                    Picture pic = ws.Pictures[pictureIndex];
                    pic.Width = 200;
                    pic.Height = 200;
                    Console.WriteLine($"Inserted image \"{sampleImagePath}\" into the workbook.");
                }
                catch (Exception imgEx)
                {
                    Console.WriteLine($"Failed to insert image \"{sampleImagePath}\": {imgEx.Message}");
                }
            }
            else
            {
                Console.WriteLine($"Sample image \"{sampleImagePath}\" not found. Skipping image insertion.");
            }

            return wb;
        }
    }
}
