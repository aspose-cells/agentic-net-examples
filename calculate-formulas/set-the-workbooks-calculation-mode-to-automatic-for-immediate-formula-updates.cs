using System;
using Aspose.Cells;

namespace SetCalculationModeAutomatic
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

                // Populate some data
                cells["A1"].PutValue(10);
                cells["A2"].PutValue(20);
                cells["A3"].PutValue(30);

                // Add a formula that sums A1:A3
                cells["B1"].Formula = "=SUM(A1:A3)";

                // Set calculation mode to Automatic for immediate updates
                // FormulaSettings.CalculationMode expects a CalcModeType enum value
                workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Automatic;

                // Force calculation to ensure the formula result is up‑to‑date
                workbook.CalculateFormula();

                Console.WriteLine("Initial calculation:");
                Console.WriteLine($"A1 = {cells["A1"].Value}");
                Console.WriteLine($"A2 = {cells["A2"].Value}");
                Console.WriteLine($"A3 = {cells["A3"].Value}");
                Console.WriteLine($"B1 (SUM) = {cells["B1"].Value}");

                // Change one of the source cells
                cells["A2"].PutValue(50);

                // Because the mode is Automatic, the dependent formula will be recalculated
                // when we invoke CalculateFormula (or when we read the value after a change)
                workbook.CalculateFormula();

                Console.WriteLine("\nAfter modifying A2:");
                Console.WriteLine($"A2 = {cells["A2"].Value}");
                Console.WriteLine($"B1 (SUM) = {cells["B1"].Value}");

                // Save the workbook to verify the result in the file
                string outputPath = System.IO.Path.Combine(Environment.CurrentDirectory, "CalculationModeAutomatic_Output.xlsx");
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}