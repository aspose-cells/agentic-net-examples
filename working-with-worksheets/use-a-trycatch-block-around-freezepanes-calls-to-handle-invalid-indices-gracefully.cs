using System;
using Aspose.Cells;

namespace FreezePanesDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Initialize a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];
            worksheet.Name = "DemoSheet";

            // Populate some sample data
            worksheet.Cells["A1"].PutValue("Item");
            worksheet.Cells["B1"].PutValue("Quantity");
            worksheet.Cells["A2"].PutValue("Apple");
            worksheet.Cells["B2"].PutValue(10);
            worksheet.Cells["A3"].PutValue("Banana");
            worksheet.Cells["B3"].PutValue(20);
            worksheet.Cells["A4"].PutValue("Total");
            worksheet.Cells["B4"].Formula = "=SUM(B2:B3)";

            // Calculate formulas so that the total is evaluated
            workbook.CalculateFormula();

            // First attempt: valid freeze pane indices
            try
            {
                // Freeze panes at row 3, column 3 with 3 frozen rows and 3 frozen columns
                // (Indices are 0‑based, so row 3 means the fourth row in Excel)
                worksheet.FreezePanes(3, 3, 3, 3);
                Console.WriteLine("Successfully froze panes at row 3, column 3.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error freezing panes (valid indices): {ex.Message}");
            }

            // Second attempt: invalid freeze pane indices (all zeros)
            try
            {
                // According to the API, row and column cannot both be zero,
                // and frozen rows/columns cannot both be zero.
                // This call is expected to throw an exception.
                worksheet.FreezePanes(0, 0, 0, 0);
                Console.WriteLine("Unexpectedly succeeded in freezing panes with invalid indices.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Handled invalid FreezePanes call gracefully: {ex.Message}");
            }

            // Demonstrate unfreezing panes
            try
            {
                worksheet.UnFreezePanes();
                Console.WriteLine("Panes have been unfrozen.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error unfreezing panes: {ex.Message}");
            }

            // Save the workbook to a file
            string outputPath = "FreezePanesDemo.xlsx";
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}