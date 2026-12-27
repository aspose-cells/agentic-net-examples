using System;
using Aspose.Cells;

namespace AsposeCellsCalculationModeDemo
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

                // Populate header
                cells["A1"].PutValue("Number");
                cells["B1"].PutValue("Double");

                // Populate data rows (2..5) and set formulas in column B
                for (int row = 2; row <= 5; row++)
                {
                    int number = row - 1; // 1,2,3,4
                    cells[row, 0].PutValue(number);               // Column A
                    cells[row, 1].Formula = $"=A{row}*2";          // Column B formula
                }

                // Set calculation mode to Automatic (fallback if AutomaticExceptTables is unavailable)
                workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Automatic;

                // Initial calculation
                workbook.CalculateFormula();

                Console.WriteLine("=== Before adding Table ===");
                Console.WriteLine($"B2 (should be 2): {cells["B2"].Value}");
                Console.WriteLine($"B3 (should be 4): {cells["B3"].Value}");

                // Change a value outside any table (still no table yet)
                cells["A2"].PutValue(10);
                // With Automatic mode the formula recalculates automatically
                Console.WriteLine("\nAfter changing A2 to 10 (no table yet):");
                Console.WriteLine($"B2 (should be 20): {cells["B2"].Value}");

                // Add a ListObject (Table) that includes the range A1:B5
                // Define the address for the table
                string tableRange = "A1:B5";
                // Add the table with a name and indicate that the first row has headers
                int tableIndex = sheet.ListObjects.Add("MyTable", tableRange, true);
                Console.WriteLine("\nTable added covering A1:B5.");

                // Change a value inside the table
                cells["A3"].PutValue(20);
                // With Automatic mode formulas inside tables recalculate automatically,
                // but we demonstrate manual recalculation for consistency with original intent
                Console.WriteLine("\nAfter changing A3 to 20 (inside table) without manual calculation:");
                Console.WriteLine($"B3 (should be 40 after recalculation): {cells["B3"].Value}");

                // Force recalculation (optional)
                workbook.CalculateFormula();
                Console.WriteLine("\nAfter manual workbook.CalculateFormula():");
                Console.WriteLine($"B3 (now updated, should be 40): {cells["B3"].Value}");

                // Save the workbook to verify the result
                string outputPath = "CalculationModeDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}