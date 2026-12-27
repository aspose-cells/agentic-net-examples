using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsCalculationDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Paths for input and output workbooks
                string inputPath = "input.xlsx";
                string outputPath = "output.xlsx";

                Workbook workbook;

                // Load existing workbook if it exists; otherwise create a new one
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    Console.WriteLine("Created a new workbook.");
                }

                // ------------------------------------------------------------
                // 1. Enable automatic calculation mode for the entire workbook
                // ------------------------------------------------------------
                workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Automatic;
                Console.WriteLine("Worksheet calculation mode set to Automatic.");

                // ------------------------------------------------------------
                // 2. Modify some data in the worksheet
                // ------------------------------------------------------------
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate sample data
                cells["A1"].PutValue("Item");
                cells["B1"].PutValue("Quantity");
                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(10);
                cells["A3"].PutValue("Orange");
                cells["B3"].PutValue(20);

                // Add a formula that sums the quantities
                cells["A4"].PutValue("Total:");
                cells["B4"].Formula = "=SUM(B2:B3)";

                Console.WriteLine("Data and formula have been written to the worksheet.");

                // ------------------------------------------------------------
                // 3. Perform a full recalculation
                // ------------------------------------------------------------
                // With Automatic mode, CalculateFormula recalculates all formulas.
                workbook.CalculateFormula();
                Console.WriteLine("Full recalculation completed.");

                // ------------------------------------------------------------
                // 4. Output the result to verify the calculation
                // ------------------------------------------------------------
                Console.WriteLine($"Calculated total (B4): {cells["B4"].StringValue}");

                // ------------------------------------------------------------
                // 5. Save the workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}