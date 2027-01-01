using System;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace EntireRowAddressDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate some sample data (optional, just for visual verification)
                for (int row = 0; row < 10; row++)
                {
                    for (int col = 0; col < 5; col++)
                    {
                        cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                    }
                }

                // Create a specific range – for example B2:C4 (zero‑based indices 1,1 to 3,2)
                AsposeRange specificRange = cells.CreateRange(1, 1, 3, 2); // B2:C4

                // Apply the EntireRow property – this expands the range to cover the whole rows
                AsposeRange entireRowRange = specificRange.EntireRow;

                // Retrieve the address of the expanded range.
                int startRowZeroBased = entireRowRange.FirstRow;               // zero‑based
                int endRowZeroBased = startRowZeroBased + entireRowRange.RowCount - 1;

                // Convert to 1‑based row numbers for display
                string rowAddress = $"{startRowZeroBased + 1}:{endRowZeroBased + 1}";

                Console.WriteLine($"Original range address: {specificRange.RefersTo}");
                Console.WriteLine($"After applying EntireRow, the address is: {rowAddress}");

                // Save the workbook so you can open it and verify the rows were selected correctly
                string outputPath = "EntireRowAddressDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}