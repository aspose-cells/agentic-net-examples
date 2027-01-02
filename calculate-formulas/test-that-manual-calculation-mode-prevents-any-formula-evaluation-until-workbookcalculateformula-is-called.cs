using System;
using Aspose.Cells;

namespace ManualCalculationModeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Set calculation mode to Manual
                workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Manual;

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate some sample data
                worksheet.Cells["A1"].PutValue(10);
                worksheet.Cells["A2"].PutValue(20);
                worksheet.Cells["A3"].PutValue(30);

                // Add a formula that sums the three numbers
                worksheet.Cells["B1"].Formula = "=SUM(A1:A3)";

                // At this point, because the workbook is in Manual mode,
                // the formula has NOT been evaluated yet.
                object preCalcValue = worksheet.Cells["B1"].Value;
                Console.WriteLine("Before calling CalculateFormula:");
                Console.WriteLine($"Cell B1 Value = {(preCalcValue == null ? "null" : preCalcValue.ToString())}");

                // Force calculation of all formulas in the workbook
                workbook.CalculateFormula();

                // After calculation, the formula result should be available
                object postCalcValue = worksheet.Cells["B1"].Value;
                Console.WriteLine("\nAfter calling CalculateFormula:");
                Console.WriteLine($"Cell B1 Value = {(postCalcValue == null ? "null" : postCalcValue.ToString())}");

                // Verify the result is as expected (10+20+30 = 60)
                if (postCalcValue != null && Convert.ToDouble(postCalcValue) == 60)
                {
                    Console.WriteLine("\nTest Passed: Manual calculation mode correctly deferred formula evaluation.");
                }
                else
                {
                    Console.WriteLine("\nTest Failed: Unexpected formula result.");
                }

                // Optionally, save the workbook to inspect the result manually
                workbook.Save("ManualCalculationModeDemo.xlsx", SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred: {ex.Message}");
            }
        }
    }
}