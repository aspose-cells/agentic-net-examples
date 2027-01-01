using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace WatermarkPdfDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input Excel and output PDF
            string inputExcelPath = "input.xlsx";
            string outputPdfPath = "output.pdf";

            // Ensure the Aspose.Cells license is set if you have one.
            // License license = new License();
            // license.SetLicense("Aspose.Cells.lic");

            // Load or create a workbook
            Workbook workbook = null;
            if (File.Exists(inputExcelPath))
            {
                try
                {
                    workbook = new Workbook(inputExcelPath);
                    Console.WriteLine($"Loaded workbook from \"{inputExcelPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook: {ex.Message}");
                    return;
                }
            }
            else
            {
                // Create a simple workbook with some data if the file does not exist
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];
                ws.Name = "SampleData";
                ws.Cells["A1"].PutValue("Product");
                ws.Cells["B1"].PutValue("Quantity");
                ws.Cells["A2"].PutValue("Apples");
                ws.Cells["B2"].PutValue(120);
                ws.Cells["A3"].PutValue("Oranges");
                ws.Cells["B3"].PutValue(85);
                Console.WriteLine($"Input file not found. Created a sample workbook in memory.");
            }

            // Create a font for the watermark text
            RenderingFont watermarkFont = new RenderingFont("Arial", 48f)
            {
                Bold = true,
                Color = Color.Red,
                Italic = false
            };

            // Create the watermark with the desired text and font
            RenderingWatermark watermark = new RenderingWatermark("CONFIDENTIAL", watermarkFont)
            {
                // Center the watermark on each page
                HAlignment = TextAlignmentType.Center,
                VAlignment = TextAlignmentType.Center,

                // Make it semi‑transparent (0 = fully transparent, 1 = fully opaque)
                Opacity = 0.5f,

                // Optional: rotate the watermark for a typical diagonal look
                Rotation = -45,

                // Scale to cover most of the page (percentage of page size)
                ScaleToPagePercent = 80,

                // Place the watermark in front of the page content
                IsBackground = false
            };

            // Configure PDF save options and attach the watermark
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Apply the watermark to every page
                Watermark = watermark,

                // Optional: one page per worksheet (set to false to keep original pagination)
                OnePagePerSheet = false
            };

            // Save the workbook as PDF with the watermark applied
            try
            {
                workbook.Save(outputPdfPath, pdfOptions);
                Console.WriteLine($"PDF saved successfully with watermark to \"{outputPdfPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving PDF: {ex.Message}");
            }
            finally
            {
                // Clean up resources
                workbook.Dispose();
            }
        }
    }
}