using System;
using Aspose.Cells;

namespace AsposeCellsCalculationOptionsDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook (in memory)
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Populate cells with data that will cause a division‑by‑zero
            cells["A1"].PutValue(10);   // Numerator
            cells["B1"].PutValue(0);    // Denominator (zero)

            // Set a formula that divides A1 by B1
            cells["C1"].Formula = "=A1/B1";

            // Before applying CalculationOptions, try default calculation
            try
            {
                workbook.CalculateFormula();
                Console.WriteLine("Default calculation completed.");
                Console.WriteLine($"Result in C1 (default): {cells["C1"].StringValue}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Default calculation threw an exception:");
                Console.WriteLine(ex.Message);
            }

            // Create CalculationOptions and set IgnoreError to true
            CalculationOptions calcOptions = new CalculationOptions
            {
                // When true, errors such as #DIV/0! are ignored and the engine continues
                IgnoreError = true
            };

            // Re‑calculate using the custom options
            try
            {
                workbook.CalculateFormula(calcOptions);
                Console.WriteLine("Calculation with IgnoreError = true completed.");
                Console.WriteLine($"Result in C1 (IgnoreError): {cells["C1"].StringValue}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Calculation with IgnoreError threw an exception:");
                Console.WriteLine(ex.Message);
            }

            // Save the workbook to verify the result in Excel
            string outputPath = "DivisionByZeroIgnoreErrorDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to: {outputPath}");
        }
    }
}