// Title: C# – Catch ArgumentOutOfRangeException for an out‑of‑range column index in Cells.Subtotal using Aspose.Cells
// Common Searches: C# catch ArgumentOutOfRangeException when calling Cells.Subtotal with invalid column index Aspose.Cells | how to validate column index before using Cells.Subtotal in Aspose.Cells .NET | example of handling out of range column index error in Aspose.Cells Subtotal operation
// Tags: Aspose.Cells Subtotal ArgumentOutOfRangeException handling | column index validation for Cells.Subtotal Aspose.Cells | C# subtotal operation error handling Aspose.Cells | Aspose.Cells Subtotal invalid column index | exception handling for Cells.Subtotal in .NET

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsSubtotalDemo
{
    // The sample creates a workbook, fills a small table, defines a range, then deliberately calls Cells.Subtotal with an out‑of‑range column index to trigger an ArgumentOutOfRangeException, which is caught and reported. It then applies Subtotal correctly on a valid column and saves the workbook as an .xlsx file.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Populate sample data (A1:C5)
            cells["A1"].PutValue("Category");
            cells["B1"].PutValue("Item");
            cells["C1"].PutValue("Amount");

            cells["A2"].PutValue("Fruit");
            cells["B2"].PutValue("Apple");
            cells["C2"].PutValue(120);

            cells["A3"].PutValue("Fruit");
            cells["B3"].PutValue("Banana");
            cells["C3"].PutValue(80);

            cells["A4"].PutValue("Vegetable");
            cells["B4"].PutValue("Carrot");
            cells["C4"].PutValue(50);

            cells["A5"].PutValue("Vegetable");
            cells["B5"].PutValue("Tomato");
            cells["C5"].PutValue(70);

            // Define the range for the subtotal operation
            int startRow = 0;          // Header row (zero‑based)
            int endRow = 5;            // Exclusive end row index
            int startColumn = 0;       // Column A (zero‑based)
            int totalColumns = 3;      // Columns A‑C

            // Deliberately use an invalid column index to demonstrate exception handling
            int invalidStartColumn = 1000; // Out‑of‑range index

            // Helper to build CellArea for the range
            CellArea GetArea(int sRow, int eRow, int sCol, int eCol)
            {
                return new CellArea
                {
                    StartRow = sRow,
                    EndRow = eRow - 1, // endRow is exclusive
                    StartColumn = sCol,
                    EndColumn = eCol - 1
                };
            }

            // Attempt subtotal with invalid column index
            try
            {
                CellArea area = GetArea(startRow, endRow, startColumn, startColumn + totalColumns);
                // Subtotal parameters: area, groupByColumn, function, columnsToSubtotal, replace, summaryBelowData, pageBreaks
                cells.Subtotal(area, invalidStartColumn, ConsolidationFunction.Sum, new int[] { startColumn }, true, true, false);
                Console.WriteLine("Subtotal applied with invalid column index (unexpected).");
            }
            catch (ArgumentOutOfRangeException ex)
            {
                Console.WriteLine("Caught ArgumentOutOfRangeException while applying Subtotal:");
                Console.WriteLine($"Message: {ex.Message}");
                Console.WriteLine("The column index provided is outside the valid range of the worksheet.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred while applying Subtotal:");
                Console.WriteLine($"Message: {ex.Message}");
            }

            // Apply Subtotal correctly using a valid column index (column A)
            try
            {
                CellArea area = GetArea(startRow, endRow, startColumn, startColumn + totalColumns);
                cells.Subtotal(area, startColumn, ConsolidationFunction.Sum, new int[] { startColumn }, true, true, false);
                Console.WriteLine("Subtotal applied successfully on column A.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Failed to apply valid Subtotal:");
                Console.WriteLine($"Message: {ex.Message}");
            }

            // Save the workbook
            string outputPath = "SubtotalDemoOutput.xlsx";
            try
            {
                // Ensure the directory exists (if a path is provided)
                string directory = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error saving the workbook:");
                Console.WriteLine($"Message: {ex.Message}");
            }
        }
    }
}
