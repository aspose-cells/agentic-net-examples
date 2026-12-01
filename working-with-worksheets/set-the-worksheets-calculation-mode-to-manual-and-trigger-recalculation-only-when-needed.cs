// Title: Setting workbook calculation to Manual and triggering on‑demand formula evaluation using Aspose.Cells for .NET
// Common Searches: Aspose.Cells set workbook calculation mode to manual C# | calculate formulas after manual mode Aspose.Cells .NET | disable automatic formula calculation in Aspose.Cells and recalculate later | how to use Workbook.CalculateFormula with manual calculation mode in C# | manual formula evaluation example Aspose.Cells .NET
// Tags: Workbook.Settings.FormulaSettings.CalculationMode property | on-demand formula calculation with Aspose.Cells | C# manual workbook calculation using Aspose.Cells | Aspose.Cells explicit CalculateFormula call | saving workbook after manual calculation Aspose.Cells

using System;
using Aspose.Cells;

namespace ManualCalculationDemo
{
    // The example creates a workbook, writes values to A1 and A2, adds a SUM formula in B1, switches the calculation mode to Manual, shows that the formula is not evaluated automatically, then calls Workbook.CalculateFormula to compute the result and saves the file.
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
                // 2. Populate some data.
                // -----------------------------------------------------------------
                cells["A1"].PutValue(10);
                cells["A2"].PutValue(20);

                // -----------------------------------------------------------------
                // 3. Add a formula that sums the two numbers.
                // -----------------------------------------------------------------
                cells["B1"].Formula = "=SUM(A1:A2)";

                // -----------------------------------------------------------------
                // 4. Set calculation mode to Manual.
                // -----------------------------------------------------------------
                workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Manual;

                // -----------------------------------------------------------------
                // 5. At this point the formula has NOT been evaluated because the
                //    workbook is in manual mode. Demonstrate this.
                // -----------------------------------------------------------------
                Console.WriteLine("Before explicit calculation:");
                Console.WriteLine($"Cell B1 Formula : {cells["B1"].Formula}");
                Console.WriteLine($"Cell B1 Value   : {(cells["B1"].Value ?? "null")}");

                // -----------------------------------------------------------------
                // 6. Perform calculation only when needed.
                // -----------------------------------------------------------------
                workbook.CalculateFormula();

                // -----------------------------------------------------------------
                // 7. Verify that the formula result is now available.
                // -----------------------------------------------------------------
                Console.WriteLine("\nAfter calling CalculateFormula():");
                Console.WriteLine($"Cell B1 Value : {cells["B1"].Value}");

                // -----------------------------------------------------------------
                // 8. Save the workbook to verify the result persists.
                // -----------------------------------------------------------------
                string outFile = "ManualCalcDemo.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to '{outFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
