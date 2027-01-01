using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsWatermarkPdf
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output PDF file
            const string outputPdfPath = "WorkbookWithWatermark.pdf";

            try
            {
                // -------------------------------------------------
                // 1. Create a sample workbook with some data
                // -------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate a few rows of data
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Quantity");
                cells["C1"].PutValue("Price");

                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(120);
                cells["C2"].PutValue(0.5);

                cells["A3"].PutValue("Banana");
                cells["B3"].PutValue(85);
                cells["C3"].PutValue(0.3);

                cells["A4"].PutValue("Total");
                cells["B4"].Formula = "SUM(B2:B3)";
                cells["C4"].Formula = "SUMPRODUCT(B2:B3,C2:C3)";

                // Calculate formulas so that totals are evaluated before saving
                workbook.CalculateFormula();

                // -------------------------------------------------
                // 2. Configure PDF save options with a semi‑transparent watermark
                // -------------------------------------------------
                // Create a rendering font for the watermark text
                RenderingFont watermarkFont = new RenderingFont("Arial", 48f)
                {
                    Bold = true,
                    Color = Color.Gray
                };

                // Create a text watermark using the rendering font
                RenderingWatermark watermark = new RenderingWatermark("CONFIDENTIAL", watermarkFont)
                {
                    Opacity = 0.5f,          // 50% opacity
                    Rotation = 45,           // rotate 45 degrees
                    ScaleToPagePercent = 50, // occupy 50% of page width
                    IsBackground = false     // place on top of page content
                };

                // Set PDF save options and assign the watermark
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    Watermark = watermark,
                    OnePagePerSheet = false // ensure watermark appears on every page
                };

                // -------------------------------------------------
                // 3. Save the workbook as PDF with the watermark applied
                // -------------------------------------------------
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"PDF saved successfully with watermark at: {outputPdfPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the PDF with watermark:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}