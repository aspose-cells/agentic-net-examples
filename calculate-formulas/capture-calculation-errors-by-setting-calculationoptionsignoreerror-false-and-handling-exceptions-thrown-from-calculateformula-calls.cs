using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet worksheet = workbook.Worksheets[0];

        // Populate some cells with data
        worksheet.Cells["A1"].PutValue(10);   // Numerator
        worksheet.Cells["A2"].PutValue(0);    // Denominator (will cause division by zero)

        // Add formulas that will generate errors
        // 1. Division by zero
        worksheet.Cells["B1"].Formula = "=A1/A2";

        // 2. Reference to an invalid range name (will cause a #NAME? error)
        worksheet.Cells["B2"].Formula = "=SUM(InvalidRange)";

        // Configure calculation options to NOT ignore errors.
        // When IgnoreError is false, Aspose.Cells will throw an exception
        // as soon as it encounters a formula evaluation error.
        CalculationOptions calcOptions = new CalculationOptions
        {
            IgnoreError = false
        };

        try
        {
            // Perform calculation with the specified options
            workbook.CalculateFormula(calcOptions);

            // If we reach this point, no error was thrown (unlikely with the above formulas)
            Console.WriteLine("Calculation completed without errors.");
            Console.WriteLine($"B1 (division result): {worksheet.Cells["B1"].Value}");
            Console.WriteLine($"B2 (invalid range result): {worksheet.Cells["B2"].Value}");
        }
        catch (Exception ex)
        {
            // Capture and display the calculation error
            Console.WriteLine("A calculation error was captured:");
            Console.WriteLine(ex.Message);
        }

        // Save the workbook so you can inspect the formulas and any partial results
        string outputPath = "CalculationErrorDemo.xlsx";
        workbook.Save(outputPath);
        Console.WriteLine($"Workbook saved to: {outputPath}");
    }
}