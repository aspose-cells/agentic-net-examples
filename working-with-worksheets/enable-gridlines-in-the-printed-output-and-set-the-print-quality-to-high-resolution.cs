using System;
using Aspose.Cells;

namespace EnableGridlinesAndHighPrintQuality
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (empty Excel file)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 1. Enable gridlines in the printed output
                // ------------------------------------------------------------
                // The PageSetup.PrintGridlines property controls whether gridlines
                // are printed. Setting it to true makes gridlines appear on the
                // printed page.
                worksheet.PageSetup.PrintGridlines = true;

                // ------------------------------------------------------------
                // 2. Set the print quality to a high resolution
                // ------------------------------------------------------------
                // PageSetup.PrintQuality specifies the DPI (dots per inch) used
                // when printing. A typical high‑resolution value is 600 DPI.
                // Values are integer; any positive number is accepted.
                worksheet.PageSetup.PrintQuality = 600;

                // (Optional) Add some sample data so the output is not empty
                worksheet.Cells["A1"].PutValue("Item");
                worksheet.Cells["B1"].PutValue("Quantity");
                worksheet.Cells["A2"].PutValue("Apples");
                worksheet.Cells["B2"].PutValue(10);
                worksheet.Cells["A3"].PutValue("Oranges");
                worksheet.Cells["B3"].PutValue(15);

                // Save the workbook to a file
                string outputPath = "GridlinesHighQuality.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Gridlines are enabled for printing and print quality is set to 600 DPI.");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors
                Console.Error.WriteLine("An error occurred while creating the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}