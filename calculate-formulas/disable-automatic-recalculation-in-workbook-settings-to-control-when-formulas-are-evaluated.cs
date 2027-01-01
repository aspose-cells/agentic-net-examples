// Title: Disable automatic formula recalculation in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set workbook calculation mode to manual | how to prevent automatic formula calculation when loading an Excel file with Aspose.Cells | disable auto recalculation of formulas on workbook open in Aspose.Cells | manual formula evaluation using Workbook.CalculateFormula in C# | turn off automatic formula evaluation in Aspose.Cells workbook settings
// Tags: Workbook.Settings.FormulaSettings.CalculationMode manual | disable auto formula recalculation Aspose.Cells | set workbook calculation mode to manual C# | prevent automatic formula evaluation Excel Aspose.Cells | preserve manual calculation setting on workbook save

using System;
using Aspose.Cells;

namespace DisableAutoRecalculationDemo
{
    // The example loads or creates an Excel workbook, disables automatic formula recalculation by setting Workbook.Settings.FormulaSettings.CalculationMode to CalcModeType.Manual, shows that formula cells remain unevaluated, performs a manual calculation with Workbook.CalculateFormula, and saves the file while retaining the manual calculation setting.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input workbook. Adjust as needed.
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            Workbook workbook = null;

            // Try to load an existing workbook; if it does not exist, create a new one with sample data.
            if (System.IO.File.Exists(inputPath))
            {
                try
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook: {ex.Message}");
                    return;
                }
            }
            else
            {
                // Create a new workbook with a simple formula.
                workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                cells["A1"].PutValue(10);
                cells["A2"].PutValue(20);
                cells["A3"].Formula = "=SUM(A1:A2)"; // This will be calculated only when we invoke CalculateFormula.

                Console.WriteLine("Created a new workbook with sample data.");
            }

            // ------------------------------------------------------------
            // Disable automatic recalculation.
            // ------------------------------------------------------------
            // The FormulaSettings.CalculationMode property controls when formulas are evaluated.
            // Setting it to Manual stops Aspose.Cells from recalculating formulas automatically.
            // The enum CalcModeType is defined in the Aspose.Cells namespace.
            // ------------------------------------------------------------
            workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Manual;
            Console.WriteLine("Automatic recalculation disabled (CalculationMode = Manual).");

            // At this point, any existing formulas remain unevaluated.
            // Demonstrate by reading the value of a formula cell before manual calculation.
            Worksheet ws = workbook.Worksheets[0];
            Cell formulaCell = ws.Cells["A3"];
            Console.WriteLine($"Before manual calculation, cell A3 value: {formulaCell.Value} (type: {formulaCell.Type})");

            // Perform manual calculation when desired.
            workbook.CalculateFormula();
            Console.WriteLine("Manual calculation performed via Workbook.CalculateFormula().");

            // Verify that the formula cell now contains the calculated result.
            Console.WriteLine($"After manual calculation, cell A3 value: {formulaCell.Value} (type: {formulaCell.Type})");

            // Save the workbook to verify that the setting persists.
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}
