using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfA2bExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook with some colored content.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Cell A1
                sheet.Cells["A1"].PutValue("Sample Text");
                Style styleA1 = sheet.Cells["A1"].GetStyle();
                styleA1.ForegroundColor = Color.FromArgb(255, 0, 120, 215); // blue shade
                styleA1.Pattern = BackgroundType.Solid;
                sheet.Cells["A1"].SetStyle(styleA1);

                // Cell B2
                sheet.Cells["B2"].PutValue("Another Cell");
                Style styleB2 = sheet.Cells["B2"].GetStyle();
                styleB2.ForegroundColor = Color.FromArgb(255, 200, 80, 0); // orange shade
                styleB2.Pattern = BackgroundType.Solid;
                sheet.Cells["B2"].SetStyle(styleB2);

                // -----------------------------------------------------------------
                // 2. Configure PDF save options for PDF/A‑2b compliance.
                // -----------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Set PDF/A‑2b compliance.
                    Compliance = PdfCompliance.PdfA2b,

                    // Optional: keep one page per worksheet (helps visual verification).
                    OnePagePerSheet = true
                };

                // -----------------------------------------------------------------
                // 3. Save the workbook as PDF with the configured options.
                // -----------------------------------------------------------------
                string outputPath = "output_PdfA2b.pdf";
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Workbook successfully saved as PDF/A‑2b to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while converting the workbook to PDF/A‑2b:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}