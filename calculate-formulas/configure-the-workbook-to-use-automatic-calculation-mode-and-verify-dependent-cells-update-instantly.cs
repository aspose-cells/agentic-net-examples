using System;
using Aspose.Cells;

namespace AsposeCellsCalculationDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Set initial value in A1
                cells["A1"].PutValue(10);

                // Set formula in B1 that depends on A1
                cells["B1"].Formula = "=A1*2";

                // Configure the workbook to use Automatic calculation mode
                // FormulaSettings.CalculationMode expects a CalcModeType enum
                workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Automatic;

                // Perform initial calculation so B1 reflects the correct value
                workbook.CalculateFormula();

                Console.WriteLine("Initial state:");
                Console.WriteLine($"A1 = {cells["A1"].IntValue}");
                Console.WriteLine($"B1 (Formula: {cells["B1"].Formula}) = {cells["B1"].IntValue}");

                // Change the source cell value
                cells["A1"].PutValue(20);

                // In Automatic mode, calling CalculateFormula updates dependent cells instantly
                workbook.CalculateFormula();

                Console.WriteLine("\nAfter updating A1 to 20:");
                Console.WriteLine($"A1 = {cells["A1"].IntValue}");
                Console.WriteLine($"B1 (Formula: {cells["B1"].Formula}) = {cells["B1"].IntValue}");

                // Verify that B1 updated correctly (should be 40)
                int expected = 40;
                int actual = cells["B1"].IntValue;
                if (actual == expected)
                {
                    Console.WriteLine("\nVerification passed: Dependent cell B1 updated instantly to the expected value.");
                }
                else
                {
                    Console.WriteLine($"\nVerification failed: Expected B1 = {expected}, but got {actual}.");
                }

                // Optionally, save the workbook to inspect the result
                string outputPath = "CalculationModeAutomaticDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}