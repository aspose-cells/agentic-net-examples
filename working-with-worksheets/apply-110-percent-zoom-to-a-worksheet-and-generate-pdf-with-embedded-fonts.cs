using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsZoomPdfExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and access the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "SampleSheet";

                // Populate some sample data
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Price");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(1.20);
                sheet.Cells["A3"].PutValue("Orange");
                sheet.Cells["B3"].PutValue(0.80);
                sheet.Cells["A4"].PutValue("Total");
                sheet.Cells["B4"].Formula = "=SUM(B2:B3)";

                // Recalculate formulas so that the total is computed
                workbook.CalculateFormula();

                // Apply 110% zoom to the worksheet (valid range is 10 to 400)
                sheet.Zoom = 110;

                // Configure PDF save options (fonts are embedded by default)
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true
                };

                // Define output PDF file path
                string outputPdfPath = "ZoomedWorkbook.pdf";

                // Save the workbook as PDF with the specified options
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"Workbook saved as PDF with 110% zoom: {outputPdfPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}