// Title: How to use Aspose.Cells for .NET to recalculate only changed cells in manual calculation mode
// Common Searches: Aspose.Cells C# recalculate only dirty cells after changing a value | how to trigger formula update in manual calculation mode using Aspose.Cells | use CalcModeType.Manual to recalc formulas on demand in .NET | manual formula recalculation example with Aspose.Cells workbook | recalculate specific Excel cells without full workbook calculation in C#
// Tags: Aspose.Cells manual calc mode C# | explicit CalculateFormula call .NET | dirty cell formula update Aspose.Cells | Excel workbook manual formula recalculation | set CalcModeType.Manual Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace ManualRecalculationDemo
{
    // The example creates a workbook, adds data and formulas, switches the workbook to manual calculation mode, performs an initial calculation, modifies a source cell (marking dependent formulas as dirty), then explicitly calls CalculateFormula to recalculate only the affected cells before saving the file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -------------------------------------------------------------
                // 1. Create a new workbook and add some data with formulas.
                // -------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Input data
                cells["A1"].PutValue(10);
                cells["A2"].PutValue(20);
                cells["A3"].PutValue(30);

                // Formula that sums the range A1:A3
                cells["B1"].Formula = "=SUM(A1:A3)";

                // Another formula that multiplies the sum by 2
                cells["C1"].Formula = "=B1*2";

                // -------------------------------------------------------------
                // 2. Configure the workbook for manual calculation.
                // -------------------------------------------------------------
                workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Manual;
                // Note: EnableCalculateOnDemand is not available in the current API version.
                // Manual mode together with explicit CalculateFormula calls provides the needed control.

                // Perform the first calculation so that formulas have values.
                workbook.CalculateFormula();

                Console.WriteLine("=== Initial Calculation ===");
                Console.WriteLine($"B1 (SUM) = {cells["B1"].Value}");
                Console.WriteLine($"C1 (B1*2) = {cells["C1"].Value}");

                // -------------------------------------------------------------
                // 3. Change a source cell (A2) – this marks the dependent
                //    formulas as dirty. No calculation is performed yet.
                // -------------------------------------------------------------
                cells["A2"].PutValue(50); // Changed from 20 to 50

                // At this point B1 and C1 still hold the old values.
                Console.WriteLine("\n=== After Changing A2 (Before Recalculation) ===");
                Console.WriteLine($"B1 (old) = {cells["B1"].Value}");
                Console.WriteLine($"C1 (old) = {cells["C1"].Value}");

                // -------------------------------------------------------------
                // 4. Trigger manual recalculation.
                // -------------------------------------------------------------
                workbook.CalculateFormula();

                Console.WriteLine("\n=== After Manual Recalculation ===");
                Console.WriteLine($"B1 (new SUM) = {cells["B1"].Value}");
                Console.WriteLine($"C1 (new B1*2) = {cells["C1"].Value}");

                // -------------------------------------------------------------
                // 5. Save the workbook (optional – demonstrates that the file
                //    contains the updated values).
                // -------------------------------------------------------------
                string outFile = "ManualRecalcDemo.xlsx";

                // Ensure the directory exists before saving
                string outDir = Path.GetDirectoryName(Path.GetFullPath(outFile));
                if (!Directory.Exists(outDir))
                {
                    Directory.CreateDirectory(outDir);
                }

                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to '{outFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
