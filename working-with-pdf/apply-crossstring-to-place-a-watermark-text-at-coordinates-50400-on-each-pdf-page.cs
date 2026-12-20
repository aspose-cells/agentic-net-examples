// Title: Add a semi‑transparent CONFIDENTIAL text watermark at coordinates (50,400) to every page when converting an Excel workbook to PDF using Aspose.Cells for .NET
// Common Searches: how to add a text watermark at (50,400) on each PDF page using Aspose.Cells C# | Aspose.Cells C# set RenderingWatermark offset X and Y when saving workbook as PDF | apply semi‑transparent CONFIDENTIAL watermark to all pages of PDF generated from Excel with Aspose.Cells | C# Aspose.Cells PdfSaveOptions watermark every page custom position | place custom watermark text on PDF pages generated from Excel workbook using Aspose.Cells .NET
// Tags: Aspose.Cells RenderingWatermark positioning | PDF watermark offset C# Aspose.Cells | Aspose.Cells PdfSaveOptions watermark each page | semi transparent text watermark .NET | Excel to PDF watermark Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsWatermarkDemo
{
    // The example loads or creates an Excel workbook, defines a semi‑transparent red Arial font, creates a RenderingWatermark with the text "CONFIDENTIAL" positioned at (50,400) points, attaches it to PdfSaveOptions, and saves the workbook as a PDF where the watermark appears on every page.
    class Program
    {
        static void Main(string[] args)
        {
            // Input Excel file (optional). If not provided, a sample workbook will be created.
            string inputExcelPath = "input.xlsx";
            string outputPdfPath = "output_with_watermark.pdf";

            Workbook workbook;

            if (System.IO.File.Exists(inputExcelPath))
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
                // Create a simple workbook with some data for demonstration.
                workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Demo";

                sheet.Cells["A1"].PutValue("Aspose.Cells Watermark Demo");
                sheet.Cells["A2"].PutValue("This worksheet will be saved as PDF with a custom watermark.");
                sheet.Cells["A4"].PutValue("Data:");
                sheet.Cells["A5"].PutValue(10);
                sheet.Cells["B5"].PutValue(20);
                sheet.Cells["C5"].PutValue(30);
                Console.WriteLine("Created a sample workbook because input file was not found.");
            }

            // Create a rendering font for the watermark text.
            RenderingFont watermarkFont = new RenderingFont("Arial", 48f)
            {
                Bold = true,
                Color = Color.FromArgb(128, 255, 0, 0) // Semi‑transparent red (opacity handled separately)
            };

            // Create the watermark with the desired text.
            RenderingWatermark watermark = new RenderingWatermark("CONFIDENTIAL", watermarkFont)
            {
                // Position the watermark at (50, 400) points from the top‑left corner of the page.
                OffsetX = 50,   // Horizontal offset in points.
                OffsetY = 400,  // Vertical offset in points.

                // Ensure the watermark is drawn over the page content.
                IsBackground = false,

                // Optional visual tweaks.
                Opacity = 0.3f,               // 30% opacity.
                Rotation = 0f,                // No rotation.
                ScaleToPagePercent = 100,     // Keep original size.
                HAlignment = TextAlignmentType.Left,
                VAlignment = TextAlignmentType.Top
            };

            // Configure PDF save options and attach the watermark.
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Apply the watermark to every page.
                Watermark = watermark,

                // Optional: one page per worksheet (set to false to keep original pagination).
                OnePagePerSheet = false
            };

            // Save the workbook as PDF with the watermark applied.
            try
            {
                workbook.Save(outputPdfPath, pdfOptions);
                Console.WriteLine($"PDF saved successfully with watermark at (50,400) to \"{outputPdfPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving PDF: {ex.Message}");
            }
        }
    }
}
