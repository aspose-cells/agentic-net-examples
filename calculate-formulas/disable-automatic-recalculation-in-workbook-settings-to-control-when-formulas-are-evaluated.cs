using System;
using System.IO;
using Aspose.Cells;

namespace DisableAutomaticRecalculation
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output workbooks
            string inputPath = "InputWorkbook.xlsx";
            string outputPathBeforeCalc = "Workbook_BeforeManualCalc.xlsx";
            string outputPathAfterCalc = "Workbook_AfterManualCalc.xlsx";

            Workbook workbook = null;

            try
            {
                // Load existing workbook if it exists; otherwise create a new one with sample data
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    Cells cells = sheet.Cells;

                    // Sample data
                    cells["A1"].PutValue(10);
                    cells["A2"].PutValue(20);
                    cells["A3"].PutValue(30);

                    // Formula that sums the three values
                    cells["B1"].Formula = "=SUM(A1:A3)";

                    Console.WriteLine("Created a new workbook with sample data and a formula in B1.");
                }

                // ------------------------------------------------------------
                // Disable automatic recalculation
                // ------------------------------------------------------------
                // Set calculation mode to Manual to prevent automatic formula evaluation
                workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Manual;
                Console.WriteLine("Automatic recalculation disabled (CalculationMode = Manual).");

                // Save workbook before manual calculation
                workbook.Save(outputPathBeforeCalc, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved (without manual calculation) to \"{outputPathBeforeCalc}\".");

                // ------------------------------------------------------------
                // Perform manual calculation when desired
                // ------------------------------------------------------------
                workbook.CalculateFormula();
                Console.WriteLine("Manual calculation performed via workbook.CalculateFormula().");

                // Save workbook after manual calculation
                workbook.Save(outputPathAfterCalc, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved (after manual calculation) to \"{outputPathAfterCalc}\".");

                // ------------------------------------------------------------
                // Display the result of the formula cell
                // ------------------------------------------------------------
                Worksheet firstSheet = workbook.Worksheets[0];
                Cell formulaCell = firstSheet.Cells["B1"];
                Console.WriteLine($"Cell B1 Formula: {formulaCell.Formula}");
                Console.WriteLine($"Cell B1 Value after manual calculation: {formulaCell.Value}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}