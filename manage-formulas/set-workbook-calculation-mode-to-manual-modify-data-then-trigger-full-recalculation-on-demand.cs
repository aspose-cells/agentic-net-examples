// Title: How to set manual calculation mode, modify cells, and recalculate formulas on demand with Aspose.Cells for .NET
// Common Searches: Aspose.Cells set calculation mode to manual C# example | recalculate all formulas after changing cell values using Aspose.Cells | disable automatic formula evaluation in Aspose.Cells workbook | trigger Workbook.CalculateFormula after editing cells in C# | save workbook before and after manual calculation with Aspose.Cells
// Tags: Aspose.Cells manual formula calculation | Workbook.CalculateFormula usage | prevent automatic recalculation Aspose.Cells | full workbook recalculation C# | save workbook before calculation Aspose.Cells

using System;
using Aspose.Cells;

namespace AsposeCellsManualCalcDemo
{
    // The example creates a new workbook, switches the calculation mode to Manual to stop automatic updates, writes numeric data and a SUM formula, saves the initial file without evaluating the formula, changes a source cell while still in Manual mode, forces a full recalculation with Workbook.CalculateFormula, and finally saves the workbook with the updated results.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and access the first worksheet
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();                     // default Xlsx format
                Worksheet sheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Set calculation mode to Manual
                // -----------------------------------------------------------------
                // This prevents automatic recalculation when cell values change.
                workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Manual;
                Console.WriteLine("Calculation mode set to: " + workbook.Settings.FormulaSettings.CalculationMode);

                // -----------------------------------------------------------------
                // 3. Populate some data and a formula that depends on the data
                // -----------------------------------------------------------------
                // Input values
                sheet.Cells["A1"].PutValue(10);
                sheet.Cells["A2"].PutValue(20);
                // Formula that sums A1 and A2
                sheet.Cells["B1"].Formula = "=SUM(A1:A2)";

                // Save initial state (formula not yet calculated)
                string initialPath = "ManualCalc_Initial.xlsx";
                workbook.Save(initialPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved (initial, without calculation) to '{initialPath}'.");

                // Display the raw (unevaluated) value of the formula cell
                Console.WriteLine($"Before any calculation, B1 value: {sheet.Cells["B1"].Value ?? "null"}");

                // -----------------------------------------------------------------
                // 4. Modify one of the source cells while still in Manual mode
                // -----------------------------------------------------------------
                sheet.Cells["A1"].PutValue(30);
                Console.WriteLine("Modified A1 to 30 while calculation mode is Manual.");

                // The formula cell B1 still holds the old cached result (if any)
                Console.WriteLine($"After modification, B1 cached value: {sheet.Cells["B1"].Value ?? "null"}");

                // -----------------------------------------------------------------
                // 5. Trigger a full recalculation on demand
                // -----------------------------------------------------------------
                workbook.CalculateFormula(); // forces full workbook recalculation
                Console.WriteLine("Workbook.CalculateFormula() invoked.");

                // Verify that the formula result is now updated
                Console.WriteLine($"After recalculation, B1 value: {sheet.Cells["B1"].Value}");

                // -----------------------------------------------------------------
                // 6. Save the workbook after recalculation
                // -----------------------------------------------------------------
                string finalPath = "ManualCalc_AfterRecalc.xlsx";
                workbook.Save(finalPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved (after recalculation) to '{finalPath}'.");
            }
            catch (Exception ex)
            {
                // Any unexpected errors are reported here – no silent failures.
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
