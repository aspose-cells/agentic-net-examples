using System;
using System.IO;
using Aspose.Cells;

namespace FormulaCalculationModeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the output workbook
            string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "ManualCalcModeDemo.xlsx");

            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and add sample data with formulas
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate some numeric data
                cells["A1"].PutValue(10);
                cells["A2"].PutValue(20);
                cells["A3"].PutValue(30);
                cells["A4"].PutValue(40);

                // Add a formula that sums the range A1:A4
                cells["B1"].Formula = "=SUM(A1:A4)";

                // Add another formula that calculates the average
                cells["B2"].Formula = "=AVERAGE(A1:A4)";

                // ------------------------------------------------------------
                // 2. Set the workbook's formula calculation mode to Manual
                // ------------------------------------------------------------
                // This disables automatic recalculation after any cell change.
                workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Manual;

                // Save the workbook in its current (unevaluated) state
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved (manual mode, formulas not yet evaluated) to: {outputPath}");

                // ------------------------------------------------------------
                // 3. Demonstrate selective recalculation
                // ------------------------------------------------------------
                // At this point formulas are not calculated because the mode is Manual.
                // Force a full recalculation when needed:
                workbook.CalculateFormula(new CalculationOptions());

                // Save after full recalculation
                string afterFullCalcPath = Path.Combine(Directory.GetCurrentDirectory(), "AfterFullRecalc.xlsx");
                workbook.Save(afterFullCalcPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook after full recalculation saved to: {afterFullCalcPath}");
                Console.WriteLine($"B1 (SUM) = {cells["B1"].Value}, B2 (AVERAGE) = {cells["B2"].Value}");

                // ------------------------------------------------------------
                // 4. Modify a single cell and recalculate only the affected sheet
                // ------------------------------------------------------------
                cells["A1"].PutValue(100); // Change a value that influences the formulas

                // Because calculation mode is Manual, the formulas are still stale.
                // Recalculate only the current worksheet instead of the whole workbook.
                sheet.CalculateFormula(new CalculationOptions(), true);

                // Save after selective recalculation
                string afterSelectiveCalcPath = Path.Combine(Directory.GetCurrentDirectory(), "AfterSelectiveRecalc.xlsx");
                workbook.Save(afterSelectiveCalcPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook after selective sheet recalculation saved to: {afterSelectiveCalcPath}");
                Console.WriteLine($"Updated B1 (SUM) = {cells["B1"].Value}, Updated B2 (AVERAGE) = {cells["B2"].Value}");

                // ------------------------------------------------------------
                // 5. Demonstrate that further changes do NOT trigger automatic calculation
                // ------------------------------------------------------------
                cells["A2"].PutValue(200);
                // No explicit calculation call here; formulas remain unchanged.
                Console.WriteLine("After changing A2 without recalculation:");
                Console.WriteLine($"B1 (SUM) still = {cells["B1"].Value}, B2 (AVERAGE) still = {cells["B2"].Value}");

                // If you need the latest values later, call CalculateFormula again.
                workbook.CalculateFormula(new CalculationOptions());
                Console.WriteLine("After explicit full recalculation:");
                Console.WriteLine($"B1 (SUM) = {cells["B1"].Value}, B2 (AVERAGE) = {cells["B2"].Value}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}