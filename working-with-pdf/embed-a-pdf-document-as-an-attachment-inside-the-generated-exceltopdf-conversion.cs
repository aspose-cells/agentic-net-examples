using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace ExcelToPdfWithAttachment
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the files used in the demo
            const string excelPath = "sample.xlsx";
            const string outputPdfPath = "output.pdf";

            try
            {
                // ------------------------------------------------------------
                // 1. Prepare a sample Excel workbook (or load an existing one)
                // ------------------------------------------------------------
                Workbook workbook;
                if (File.Exists(excelPath))
                {
                    workbook = new Workbook(excelPath);
                    Console.WriteLine($"Loaded existing workbook: {excelPath}");
                }
                else
                {
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "Demo";

                    // Populate some data
                    sheet.Cells["A1"].PutValue("Product");
                    sheet.Cells["B1"].PutValue("Quantity");
                    sheet.Cells["A2"].PutValue("Apple");
                    sheet.Cells["B2"].PutValue(10);
                    sheet.Cells["A3"].PutValue("Banana");
                    sheet.Cells["B3"].PutValue(20);
                    sheet.Cells["A4"].PutValue("Total");
                    sheet.Cells["B4"].Formula = "=SUM(B2:B3)";

                    // Calculate formulas so that the total is evaluated
                    workbook.CalculateFormula();

                    // Save the sample workbook for reference
                    workbook.Save(excelPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Created sample workbook: {excelPath}");
                }

                // ------------------------------------------------------------
                // 2. Convert the workbook to PDF using Aspose.Cells
                // ------------------------------------------------------------
                var pdfSaveOptions = new PdfSaveOptions
                {
                    // Example of a custom option – you can adjust as needed
                    OnePagePerSheet = false,
                    Compliance = PdfCompliance.PdfA1b
                };

                workbook.Save(outputPdfPath, pdfSaveOptions);
                Console.WriteLine($"Workbook converted to PDF: {outputPdfPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}