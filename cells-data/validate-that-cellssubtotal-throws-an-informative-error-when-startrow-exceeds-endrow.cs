using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsSubtotalValidation
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate a small data range (A1:B5) for demonstration
                cells["A1"].PutValue("Item");
                cells["B1"].PutValue("Quantity");
                for (int i = 2; i <= 5; i++)
                {
                    cells[$"A{i}"].PutValue($"Item {i - 1}");
                    cells[$"B{i}"].PutValue(i * 10);
                }

                // Helper to attempt a subtotal operation and capture any exception
                void TrySubtotal(int startRow, int endRow, int startColumn, int endColumn, string description)
                {
                    try
                    {
                        Console.WriteLine($"Attempting Subtotal: {description}");

                        // Define the cell area for the subtotal operation
                        CellArea area = CellArea.CreateCellArea(startRow, startColumn, endRow, endColumn);

                        // Apply subtotal:
                        //   groupBy      = 0 (first column)
                        //   function     = Sum
                        //   subtotalCols = second column (index 1)
                        //   replace      = true
                        //   summaryBelow = true
                        //   summaryRight = false
                        cells.Subtotal(
                            area,
                            0,
                            ConsolidationFunction.Sum,
                            new int[] { 1 },
                            true,
                            true,
                            false);

                        Console.WriteLine("Subtotal applied successfully.\n");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Caught exception: {ex.GetType().Name}");
                        Console.WriteLine($"Message: {ex.Message}\n");
                    }
                }

                // 1. Valid call (startRow <= endRow) – should succeed
                TrySubtotal(
                    startRow: 0,   // Row 1 (0‑based)
                    endRow: 4,     // Row 5
                    startColumn: 0,
                    endColumn: 1,
                    description: "Valid range (rows 0‑4)");

                // 2. Invalid call (startRow > endRow) – should throw informative error
                TrySubtotal(
                    startRow: 5,   // Row 6 (beyond data)
                    endRow: 3,     // Row 4
                    startColumn: 0,
                    endColumn: 1,
                    description: "Invalid range (startRow > endRow)");

                // Save the workbook to verify that the valid subtotal was written
                string outputPath = "SubtotalValidationResult.xlsx";
                try
                {
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved to '{outputPath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to save workbook: {ex.GetType().Name} - {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                // Catch any unexpected errors
                Console.WriteLine($"Unexpected error: {ex.GetType().Name} - {ex.Message}");
            }
        }
    }
}