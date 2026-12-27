using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsCalculationModeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to an optional existing workbook. If the file does not exist, a new workbook will be created.
            string inputPath = "InputWorkbook.xlsx";
            string outputPath = "OutputWorkbook.xlsx";

            Workbook workbook = null;

            try
            {
                if (File.Exists(inputPath))
                {
                    // Load existing workbook
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    // Create a new workbook if the input file is missing
                    workbook = new Workbook();
                    Console.WriteLine("Input file not found. Created a new workbook.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading workbook: {ex.Message}");
                return;
            }

            // ------------------------------------------------------------
            // 1. Set calculation mode to Manual
            // ------------------------------------------------------------
            try
            {
                workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Manual;
                Console.WriteLine("Workbook calculation mode set to Manual.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to set calculation mode: {ex.Message}");
                return;
            }

            // ------------------------------------------------------------
            // 2. Prepare sample data and a formula
            // ------------------------------------------------------------
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Populate some numeric data
            cells["A1"].PutValue(10);
            cells["A2"].PutValue(20);
            cells["A3"].PutValue(30);

            // Insert a formula that sums the range A1:A3
            cells["B1"].Formula = "=SUM(A1:A3)";
            Console.WriteLine("Inserted formula \"=SUM(A1:A3)\" into B1.");

            // Because calculation mode is Manual, the formula result is not yet calculated.
            // We can explicitly calculate it when needed.
            Console.WriteLine("Calculating formulas for the first time (required after inserting the formula).");
            try
            {
                workbook.CalculateFormula();
                Console.WriteLine($"Initial formula result in B1: {cells["B1"].StringValue}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during initial calculation: {ex.Message}");
                return;
            }

            // ------------------------------------------------------------
            // 3. Modify a source cell and recalculate only when needed
            // ------------------------------------------------------------
            Console.WriteLine("Modifying source cell A2 from 20 to 50.");
            cells["A2"].PutValue(50);

            // At this point, because the mode is Manual, the formula result is stale.
            // Recalculate explicitly.
            Console.WriteLine("Recalculating formulas after data change.");
            try
            {
                workbook.CalculateFormula();
                Console.WriteLine($"Updated formula result in B1: {cells["B1"].StringValue}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during recalculation: {ex.Message}");
                return;
            }

            // ------------------------------------------------------------
            // 4. Save the workbook
            // ------------------------------------------------------------
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}