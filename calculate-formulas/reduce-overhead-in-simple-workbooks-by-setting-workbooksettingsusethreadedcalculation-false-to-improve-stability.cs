using System;
using Aspose.Cells;
using System.IO;

namespace ReduceWorkbookOverhead
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output workbook
            string outputPath = "ReducedOverheadWorkbook.xlsx";

            try
            {
                // Create a new workbook (in-memory)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // Populate some sample data and formulas
                sheet.Cells["A1"].PutValue("Item");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["C1"].PutValue("Unit Price");
                sheet.Cells["D1"].PutValue("Total");

                // Sample rows
                for (int i = 2; i <= 6; i++)
                {
                    sheet.Cells[$"A{i}"].PutValue($"Product {i - 1}");
                    sheet.Cells[$"B{i}"].PutValue(i * 2);               // Quantity
                    sheet.Cells[$"C{i}"].PutValue(5.5 + i);            // Unit Price
                    // Formula for Total = Quantity * Unit Price
                    sheet.Cells[$"D{i}"].Formula = $"=B{i}*C{i}";
                }

                // NOTE: The UseThreadedCalculation property is not available in recent Aspose.Cells versions.
                // Threaded calculation is managed internally; no explicit setting is required here.

                // Force a full calculation (optional, demonstrates that formulas are evaluated)
                workbook.CalculateFormula();

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook to disk
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Report any errors without hiding them
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}