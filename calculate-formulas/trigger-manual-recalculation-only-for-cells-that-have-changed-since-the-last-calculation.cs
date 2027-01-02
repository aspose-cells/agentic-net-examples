using System;
using System.IO;
using Aspose.Cells;

namespace ManualPartialRecalculationDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the input workbook (replace with an actual file if needed)
                string inputPath = "InputWorkbook.xlsx";
                // Path to the output workbook
                string outputPath = "OutputWorkbook.xlsx";

                // Ensure the Aspose.Cells license is set if you have one.
                // License license = new License();
                // license.SetLicense("Aspose.Cells.lic");

                // -----------------------------------------------------------------
                // 1. Load the workbook (or create a new one if the file does not exist)
                // -----------------------------------------------------------------
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook \"{inputPath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    // Populate some initial data and formulas
                    ws.Cells["A1"].PutValue(10);
                    ws.Cells["A2"].PutValue(20);
                    ws.Cells["A3"].Formula = "=SUM(A1:A2)";
                    ws.Cells["B1"].PutValue(5);
                    ws.Cells["B2"].PutValue(15);
                    ws.Cells["B3"].Formula = "=SUM(B1:B2)";
                    Console.WriteLine("Created a new workbook with sample data.");
                }

                // -----------------------------------------------------------------
                // 2. Switch calculation mode to Manual
                // -----------------------------------------------------------------
                workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Manual;
                Console.WriteLine("Calculation mode set to Manual.");

                // -----------------------------------------------------------------
                // 3. Perform an initial full calculation so that the workbook has a
                //    known baseline. This also clears the \"dirty\" flag on all cells.
                // -----------------------------------------------------------------
                workbook.CalculateFormula();
                Console.WriteLine("Initial full calculation completed.");

                // -----------------------------------------------------------------
                // 4. Modify a subset of cells – only these cells should be marked as
                //    dirty and trigger recalculation.
                // -----------------------------------------------------------------
                Worksheet sheet = workbook.Worksheets[0];
                // Change A1 and B2 – both affect the SUM formulas in A3 and B3
                sheet.Cells["A1"].PutValue(30); // previously 10
                sheet.Cells["B2"].PutValue(25); // previously 15
                Console.WriteLine("Modified cells A1 and B2.");

                // -----------------------------------------------------------------
                // 5. Recalculate only the cells that are dirty (i.e., changed since
                //    the last calculation). The overload with a boolean flag set to false
                //    limits the calculation to dirty cells.
                // -----------------------------------------------------------------
                workbook.CalculateFormula(false);
                Console.WriteLine("Partial recalculation (dirty cells only) completed.");

                // -----------------------------------------------------------------
                // 6. Verify results by reading the calculated values.
                // -----------------------------------------------------------------
                Console.WriteLine($"A3 (SUM of A1:A2) = {sheet.Cells["A3"].Value}");
                Console.WriteLine($"B3 (SUM of B1:B2) = {sheet.Cells["B3"].Value}");

                // -----------------------------------------------------------------
                // 7. Save the workbook.
                // -----------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");

                // -----------------------------------------------------------------
                // 8. Clean up (optional for console apps)
                // -----------------------------------------------------------------
                workbook.Dispose();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}