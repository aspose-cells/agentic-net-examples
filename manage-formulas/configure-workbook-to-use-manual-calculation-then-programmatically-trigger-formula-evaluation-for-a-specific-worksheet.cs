using System;
using Aspose.Cells;

namespace ManualCalculationDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (default format is Xlsx)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DataSheet";

                // Populate some sample data
                Cells cells = sheet.Cells;
                cells["A1"].PutValue("Quantity");
                cells["B1"].PutValue("Price");
                cells["A2"].PutValue(5);
                cells["B2"].PutValue(12.5);
                cells["A3"].PutValue(3);
                cells["B3"].PutValue(7.8);

                // Insert a formula that calculates total price.
                cells["C1"].PutValue("Total");
                cells["C2"].Formula = "=SUMPRODUCT(A2:A3,B2:B3)";

                // -----------------------------------------------------------------
                // Configure the workbook to use Manual calculation mode
                // -----------------------------------------------------------------
                workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Manual;

                // At this point, formulas are not evaluated automatically.
                // Verify that the formula cell still shows the formula text.
                Console.WriteLine("Before manual calculation:");
                Console.WriteLine($"C2 Formula: {cells["C2"].Formula}");
                Console.WriteLine($"C2 Value (should be empty or zero): {cells["C2"].Value}");

                // -----------------------------------------------------------------
                // Programmatically trigger formula evaluation for the specific worksheet
                // -----------------------------------------------------------------
                // Worksheet.CalculateFormula requires CalculationOptions and a recursive flag.
                CalculationOptions calcOptions = new CalculationOptions();
                sheet.CalculateFormula(calcOptions, false);

                // After calculation, the result should be populated.
                Console.WriteLine("\nAfter manual calculation (Worksheet.CalculateFormula):");
                Console.WriteLine($"C2 Value: {cells["C2"].Value}");

                // Optionally, you can also recalculate the entire workbook:
                // workbook.CalculateFormula();

                // Save the workbook to verify the result in Excel
                string outputPath = "ManualCalculationDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}