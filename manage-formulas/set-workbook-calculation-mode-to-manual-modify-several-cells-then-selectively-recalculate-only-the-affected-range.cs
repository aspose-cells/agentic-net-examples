// Title: How to set manual calculation mode and recalculate specific cell ranges with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set workbook calculation mode to manual | Recalculate only changed cells in Aspose.Cells using CalculateFormula | Partial formula evaluation in Aspose.Cells .NET example | Update a single cell formula after changing dependent values with Aspose.Cells | Save workbook after manual calculations using Aspose.Cells C#
// Tags: WorkbookSettings FormulaSettings CalcModeType.Manual | CalculateFormula range-specific evaluation Aspose.Cells | selective formula recalculation after cell update | saving workbook to XLSX after manual calculation | C# example of partial formula evaluation

using System;
using Aspose.Cells;

namespace AsposeCellsManualCalcDemo
{
    // The example creates a new workbook, switches the calculation mode to Manual via WorkbookSettings, fills cells with values and formulas, and demonstrates how to recalculate only the affected cells using the CalculateFormula method for specific ranges (A1 and A2). It also shows updating a dependent cell, performing a selective recalculation, and finally saving the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and set calculation mode to Manual
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();

                // Access the FormulaSettings through WorkbookSettings
                workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Manual;
                Console.WriteLine("Calculation mode set to: " + workbook.Settings.FormulaSettings.CalculationMode);

                // -----------------------------------------------------------------
                // 2. Populate some cells with values and formulas
                // -----------------------------------------------------------------
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Simple values
                cells["B1"].PutValue(5);          // B1 = 5
                cells["C1"].PutValue(10);         // C1 = 10

                // Formula that depends on B1 and C1
                cells["A1"].Formula = "=B1+C1";   // A1 = B1 + C1 (should be 15 after calculation)

                // Another independent formula
                cells["A2"].Formula = "=B2*2";    // B2 is empty now, result will be 0

                // Because calculation mode is Manual, formulas are NOT evaluated yet
                Console.WriteLine("\n--- Before any calculation (Manual mode) ---");
                PrintCellValues(cells, new[] { "A1", "A2", "B1", "C1" });

                // -----------------------------------------------------------------
                // 3. Recalculate only the range that contains the changed formula (A1)
                // -----------------------------------------------------------------
                // Aspose.Cells provides an overload that accepts a range address.
                // This will evaluate formulas only inside the specified range.
                sheet.CalculateFormula("A1");

                Console.WriteLine("\n--- After recalculating range A1 ---");
                PrintCellValues(cells, new[] { "A1", "A2", "B1", "C1" });

                // -----------------------------------------------------------------
                // 4. Modify a value that affects another formula and recalculate that range
                // -----------------------------------------------------------------
                cells["B2"].PutValue(7);          // B2 = 7, now A2 formula depends on this value

                // Recalculate only A2 (the affected cell)
                sheet.CalculateFormula("A2");

                Console.WriteLine("\n--- After updating B2 and recalculating range A2 ---");
                PrintCellValues(cells, new[] { "A1", "A2", "B1", "B2", "C1" });

                // -----------------------------------------------------------------
                // 5. Save the workbook (optional)
                // -----------------------------------------------------------------
                string outFile = "ManualCalcDemo.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to '{outFile}'.");
            }
            catch (Exception ex)
            {
                // Any unexpected error will be printed to the console.
                Console.WriteLine("Error: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static void PrintCellValues(Cells cells, string[] addresses)
        {
            foreach (string addr in addresses)
            {
                Cell cell = cells[addr];
                string value = cell.IsFormula ? $"Formula={cell.Formula}, Value={cell.StringValue}" : cell.StringValue;
                Console.WriteLine($"{addr}: {value}");
            }
        }
    }
}
