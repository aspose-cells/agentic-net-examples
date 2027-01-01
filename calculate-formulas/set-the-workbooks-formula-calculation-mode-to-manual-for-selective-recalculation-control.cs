// Title: Set Aspose.Cells .NET workbook to manual calculation mode and recalculate specific worksheets or cells
// Common Searches: Aspose.Cells C# set workbook calculation mode to manual | how to recalculate only one worksheet after cell update in Aspose.Cells | manual formula evaluation example using Aspose.Cells .NET | selective formula recalculation for specific cells in Aspose.Cells | using Worksheet.CalculateFormula with CalculationOptions in C#
// Tags: Aspose.Cells manual calculation setting | selective worksheet recalculation Aspose.Cells | calculate specific cell range Aspose.Cells | disable automatic formula calculation C# | partial formula recompute Aspose.Cells workbook

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsFormulaManualModeDemo
{
    // The example creates a new workbook, switches the formula calculation mode to Manual, demonstrates that formulas stay unevaluated until CalculateFormula is called, updates a source cell, performs selective recalculation of only the affected worksheet using Worksheet.CalculateFormula with CalculationOptions, saves the file, and shows how to recalculate a single cell range after manually altering a formula result.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet.
                // ------------------------------------------------------------
                Workbook workbook = new Workbook(); // default Xlsx format
                Worksheet sheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 2. Populate some data and a formula.
                // ------------------------------------------------------------
                // A1 = 10, A2 = 20
                sheet.Cells["A1"].PutValue(10);
                sheet.Cells["A2"].PutValue(20);

                // B1 = =SUM(A1:A2)  (will sum the two numbers)
                sheet.Cells["B1"].Formula = "=SUM(A1:A2)";

                // ------------------------------------------------------------
                // 3. Switch formula calculation mode to Manual.
                // ------------------------------------------------------------
                workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Manual;
                Console.WriteLine("Calculation mode set to: " + workbook.Settings.FormulaSettings.CalculationMode);

                // ------------------------------------------------------------
                // 4. Show that the formula result is NOT calculated yet.
                // ------------------------------------------------------------
                Console.WriteLine("\n--- BEFORE manual calculation ---");
                Console.WriteLine("B1 (formula) value: " + sheet.Cells["B1"].StringValue); // empty or cached

                // ------------------------------------------------------------
                // 5. Perform a manual calculation for the whole workbook.
                // ------------------------------------------------------------
                workbook.CalculateFormula();

                Console.WriteLine("\n--- AFTER manual calculation (full workbook) ---");
                Console.WriteLine("B1 (formula) value: " + sheet.Cells["B1"].StringValue); // should be 30

                // ------------------------------------------------------------
                // 6. Change a source cell (A1) and demonstrate selective recalculation.
                // ------------------------------------------------------------
                sheet.Cells["A1"].PutValue(40); // change from 10 to 40

                // Because we are in Manual mode, B1 still shows the old result (30).
                Console.WriteLine("\n--- AFTER changing A1, BEFORE selective recalculation ---");
                Console.WriteLine("A1 new value: " + sheet.Cells["A1"].StringValue);
                Console.WriteLine("B1 still shows: " + sheet.Cells["B1"].StringValue);

                // ------------------------------------------------------------
                // 7. Recalculate only the worksheet that contains the changed cells.
                // ------------------------------------------------------------
                // Worksheet.CalculateFormula requires CalculationOptions and a recursive flag.
                CalculationOptions calcOptions = new CalculationOptions();
                sheet.CalculateFormula(calcOptions, true); // recalc this worksheet only

                Console.WriteLine("\n--- AFTER selective recalculation of the worksheet ---");
                Console.WriteLine("B1 updated value: " + sheet.Cells["B1"].StringValue); // should be 60 (40+20)

                // ------------------------------------------------------------
                // 8. Save the workbook to verify the result in Excel.
                // ------------------------------------------------------------
                string outPath = "ManualCalculationDemo.xlsx";
                workbook.Save(outPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to '{outPath}'. Open it in Excel to see the final values.");

                // ------------------------------------------------------------
                // 9. Optional: Demonstrate recalculating a single cell range.
                // ------------------------------------------------------------
                // Corrupt B1's value.
                sheet.Cells["B1"].PutValue(0);
                Console.WriteLine("\n--- After corrupting B1, before range recalculation ---");
                Console.WriteLine("B1 value: " + sheet.Cells["B1"].StringValue);

                // Recalculate the worksheet again (only B1 contains a formula, so only it changes).
                sheet.CalculateFormula(calcOptions, true);

                Console.WriteLine("\n--- After recalculating only B1 (via worksheet recalculation) ---");
                Console.WriteLine("B1 value: " + sheet.Cells["B1"].StringValue);
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error: " + ex.Message);
            }
        }
    }
}
