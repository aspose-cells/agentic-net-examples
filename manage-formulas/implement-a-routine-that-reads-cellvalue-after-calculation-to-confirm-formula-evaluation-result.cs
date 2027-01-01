using System;
using Aspose.Cells;

namespace AsposeCellsFormulaCheck
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate some data in column A (A1:A3)
                worksheet.Cells["A1"].PutValue(10);
                worksheet.Cells["A2"].PutValue(20);
                worksheet.Cells["A3"].PutValue(30);

                // Set a formula in B2 to sum the values in A1:A3
                Cell formulaCell = worksheet.Cells["B2"];
                formulaCell.Formula = "=SUM(A1:A3)";

                // Before calculation, the cell's Value will be the formula string
                Console.WriteLine("Before calculation:");
                Console.WriteLine($"Cell B2 Formula: {formulaCell.Formula}");
                Console.WriteLine($"Cell B2 Value (raw): {formulaCell.Value ?? "null"}");

                // Calculate all formulas in the workbook
                workbook.CalculateFormula();

                // After calculation, read the evaluated value
                Console.WriteLine("\nAfter calculation:");
                // The Value property returns an object; we can cast or use ToString()
                object evaluatedValue = formulaCell.Value;
                Console.WriteLine($"Cell B2 Evaluated Value (object): {evaluatedValue}");
                // For convenience, also display as string and numeric types if possible
                Console.WriteLine($"Cell B2 StringValue: {formulaCell.StringValue}");
                Console.WriteLine($"Cell B2 DoubleValue: {formulaCell.DoubleValue}");

                // Verify that the result matches the expected sum (10+20+30 = 60)
                double expected = 60.0;
                if (Math.Abs(formulaCell.DoubleValue - expected) < 1e-9)
                {
                    Console.WriteLine("\nFormula evaluation confirmed: result is correct.");
                }
                else
                {
                    Console.WriteLine($"\nFormula evaluation mismatch: expected {expected}, got {formulaCell.DoubleValue}");
                }

                // Optionally, save the workbook to inspect the result manually
                string outputPath = "FormulaCheckResult.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"\nWorkbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors; do not hide failures
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}