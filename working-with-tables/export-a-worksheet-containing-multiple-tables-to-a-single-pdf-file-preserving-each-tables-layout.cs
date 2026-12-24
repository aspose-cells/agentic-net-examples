using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace ExportMultipleTablesToPdf
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "TablesSheet";

                // -----------------------------------------------------------------
                // 2. Populate data for the first table (A1:C5).
                // -----------------------------------------------------------------
                worksheet.Cells["A1"].PutValue("ID");
                worksheet.Cells["B1"].PutValue("Product");
                worksheet.Cells["C1"].PutValue("Price");

                for (int i = 2; i <= 5; i++)
                {
                    worksheet.Cells[$"A{i}"].PutValue(i - 1);
                    worksheet.Cells[$"B{i}"].PutValue($"Product {i - 1}");
                    worksheet.Cells[$"C{i}"].PutValue(10.0 * (i - 1));
                }

                // -----------------------------------------------------------------
                // 3. Populate data for the second table (E1:G5).
                // -----------------------------------------------------------------
                worksheet.Cells["E1"].PutValue("OrderID");
                worksheet.Cells["F1"].PutValue("Customer");
                worksheet.Cells["G1"].PutValue("Quantity");

                for (int i = 2; i <= 5; i++)
                {
                    worksheet.Cells[$"E{i}"].PutValue(1000 + i);
                    worksheet.Cells[$"F{i}"].PutValue($"Customer {i - 1}");
                    worksheet.Cells[$"G{i}"].PutValue(i * 2);
                }

                // -----------------------------------------------------------------
                // 4. Adjust column widths for better appearance.
                // -----------------------------------------------------------------
                worksheet.AutoFitColumns();

                // -----------------------------------------------------------------
                // 5. Set up PDF save options.
                // -----------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Keep each worksheet on a single page (optional, since we have only one sheet)
                    OnePagePerSheet = true
                };

                // -----------------------------------------------------------------
                // 6. Save the workbook as a PDF file.
                // -----------------------------------------------------------------
                string outputPath = "MultipleTables.pdf";
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"PDF file successfully created: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while exporting tables to PDF:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}