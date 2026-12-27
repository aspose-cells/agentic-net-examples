using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace SolidGridlinesPdfDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sample data so gridlines are visible
                sheet.Cells["A1"].PutValue("Item");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue(15);
                sheet.Cells["A4"].PutValue("Total");
                sheet.Cells["B4"].Formula = "=SUM(B2:B3)";

                // 3. Ensure gridlines are turned on for the worksheet
                sheet.IsGridlinesVisible = true;

                // 4. Configure PDF save options to render solid (hair) gridlines
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Hair type renders solid lines (the only solid option available)
                    GridlineType = GridlineType.Hair,
                    // Optional: one page per sheet for easier visual verification
                    OnePagePerSheet = true
                };

                // 5. Save the workbook as PDF
                string outputPath = "SolidGridlines.pdf";
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"PDF saved successfully to '{outputPath}'.");
                Console.WriteLine("Open the PDF and verify that the gridlines are solid (continuous) lines.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while generating the PDF:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}