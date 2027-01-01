// Title: Disable automatic formula calculation, edit cells, and manually recalculate formulas with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set workbook calculation mode to manual | disable auto formula recalculation in Aspose.Cells and recalc later | update cell values without triggering calculation in Aspose.Cells | manually invoke CalculateFormula after changing source cells Aspose.Cells | prevent automatic formula updates when modifying cells in a .NET workbook | Aspose.Cells example for manual calculation mode and formula refresh
// Tags: manual formula calculation Aspose.Cells | CalculateFormula API usage | turn off auto calculation workbook | recalculate dependent formulas .NET | cell value change without auto recalc | save workbook after manual formula evaluation

using System;
using Aspose.Cells;

namespace AsposeCellsFormulaDemo
{
    // The example creates a new Workbook, switches the FormulaSettings.CalculationMode to Manual to stop automatic updates, changes the values of cells A1 and A2 while the dependent formula in B1 remains stale, then calls workbook.CalculateFormula() to recompute all formulas, verifies the updated result, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // -----------------------------------------------------------------
                // 2. Populate initial data and a dependent formula.
                //    A1 = 10
                //    A2 = 20
                //    B1 = =SUM(A1:A2)   (will sum the two values)
                // -----------------------------------------------------------------
                cells["A1"].PutValue(10);
                cells["A2"].PutValue(20);
                cells["B1"].Formula = "=SUM(A1:A2)";

                // -----------------------------------------------------------------
                // 3. Disable automatic calculation.  Formulas will not be
                //    recalculated when cell values change.
                // -----------------------------------------------------------------
                workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Manual;

                // Verify that the mode is indeed manual.
                Console.WriteLine("Calculation mode set to: " + workbook.Settings.FormulaSettings.CalculationMode);

                // -----------------------------------------------------------------
                // 4. Modify the source cells.  At this point B1 still holds the
                //    result of the original calculation (30) because auto‑calc
                //    is disabled.
                // -----------------------------------------------------------------
                cells["A1"].PutValue(30);
                cells["A2"].PutValue(40);

                // Show the stale value before manual calculation.
                Console.WriteLine("Before manual calculation, B1 = " + cells["B1"].StringValue);

                // -----------------------------------------------------------------
                // 5. Manually trigger calculation of all formulas in the workbook.
                // -----------------------------------------------------------------
                workbook.CalculateFormula();

                // -----------------------------------------------------------------
                // 6. Verify that the dependent formula has been updated.
                // -----------------------------------------------------------------
                Console.WriteLine("After manual calculation, B1 = " + cells["B1"].StringValue);

                // -----------------------------------------------------------------
                // 7. Save the workbook to disk so you can inspect it manually.
                // -----------------------------------------------------------------
                string outputPath = "FormulaDemo_Output.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine("Workbook saved to: " + outputPath);
            }
            catch (Exception ex)
            {
                // Any unexpected error will be printed to the console.
                Console.WriteLine("Error: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
