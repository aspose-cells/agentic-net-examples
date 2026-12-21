// Title: Disable automatic formula calculation, insert formulas, and manually recalculate selected worksheets with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set workbook calculation mode to manual | how to add formulas without triggering calculation in Aspose.Cells | calculate only one worksheet using Worksheet.CalculateFormula in C# | manual formula evaluation for specific sheets with Aspose.Cells .NET | save workbook after manual calculation Aspose.Cells example | disable auto calculation and recalc later Aspose.Cells C#
// Tags: manual calculation mode Aspose.Cells | Worksheet.CalculateFormula C# | insert formulas without auto evaluation Aspose.Cells | calculate specific worksheet Aspose.Cells | save workbook after manual calculation Aspose.Cells | Aspose.Cells calculation options recursive

using System;
using Aspose.Cells;

namespace AsposeCellsManualCalcDemo
{
    // The example creates a new workbook, switches the calculation mode to Manual to prevent automatic formula evaluation, adds raw data and formulas to two worksheets, manually triggers calculation on the first sheet with Worksheet.CalculateFormula, verifies the results, then explicitly calculates the second sheet, displays the updated values, and finally saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (default format is Xlsx)
                Workbook workbook = new Workbook();

                // ------------------------------------------------------------
                // 1. Disable automatic calculation for the entire workbook
                // ------------------------------------------------------------
                // Set calculation mode to Manual so formulas are not evaluated automatically
                workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Manual;

                // ------------------------------------------------------------
                // 2. Insert formulas into two different worksheets
                // ------------------------------------------------------------
                // Worksheet 1 – default sheet
                Worksheet sheet1 = workbook.Worksheets[0];
                sheet1.Name = "Summary";

                // Put some raw data
                sheet1.Cells["A1"].PutValue("Quantity");
                sheet1.Cells["B1"].PutValue("Unit Price");
                sheet1.Cells["A2"].PutValue(10);
                sheet1.Cells["B2"].PutValue(15.5);
                sheet1.Cells["A3"].PutValue(7);
                sheet1.Cells["B3"].PutValue(22.3);

                // Insert formulas (they will stay unevaluated because of manual mode)
                sheet1.Cells["C1"].PutValue("Total");
                sheet1.Cells["C2"].Formula = "=A2*B2";
                sheet1.Cells["C3"].Formula = "=A3*B3";

                // Worksheet 2 – added explicitly
                int sheet2Index = workbook.Worksheets.Add();
                Worksheet sheet2 = workbook.Worksheets[sheet2Index];
                sheet2.Name = "Details";

                // Raw data for sheet2
                sheet2.Cells["A1"].PutValue("Item");
                sheet2.Cells["B1"].PutValue("Price");
                sheet2.Cells["A2"].PutValue("Pen");
                sheet2.Cells["B2"].PutValue(1.2);
                sheet2.Cells["A3"].PutValue("Notebook");
                sheet2.Cells["B3"].PutValue(3.5);

                // Insert a formula that sums the prices
                sheet2.Cells["C1"].PutValue("Sum");
                sheet2.Cells["C2"].Formula = "=SUM(B2:B3)";

                // ------------------------------------------------------------
                // 3. Manually trigger calculation only for the first worksheet
                // ------------------------------------------------------------
                // Use CalculationOptions with default settings; 'true' enables recursive calculation.
                sheet1.CalculateFormula(new CalculationOptions(), true);

                // ------------------------------------------------------------
                // 4. Display results to verify which formulas were calculated
                // ------------------------------------------------------------
                Console.WriteLine("=== After calculating only 'Summary' sheet ===");
                Console.WriteLine($"Sheet: {sheet1.Name}");
                Console.WriteLine($"C2 (should be 155): {sheet1.Cells["C2"].Value}");
                Console.WriteLine($"C3 (should be 156.1): {sheet1.Cells["C3"].Value}");

                Console.WriteLine($"\nSheet: {sheet2.Name}");
                Console.WriteLine($"C2 (still a formula, not calculated): {sheet2.Cells["C2"].Value}");

                // ------------------------------------------------------------
                // 5. Now calculate the second worksheet explicitly
                // ------------------------------------------------------------
                sheet2.CalculateFormula(new CalculationOptions(), true);

                Console.WriteLine("\n=== After additionally calculating 'Details' sheet ===");
                Console.WriteLine($"Sheet: {sheet2.Name}");
                Console.WriteLine($"C2 (should be 4.7): {sheet2.Cells["C2"].Value}");

                // ------------------------------------------------------------
                // 6. Save the workbook to verify the persisted values
                // ------------------------------------------------------------
                string outFile = "ManualCalculationDemo.xlsx";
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
