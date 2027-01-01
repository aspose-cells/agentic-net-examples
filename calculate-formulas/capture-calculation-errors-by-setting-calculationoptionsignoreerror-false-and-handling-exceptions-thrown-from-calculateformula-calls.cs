// Title: Handling calculation errors in Aspose.Cells for .NET by disabling IgnoreError and catching exceptions from CalculateFormula
// Common Searches: Aspose.Cells CalculateFormula throws exception on division by zero when IgnoreError is false | C# capture Excel formula errors using Aspose.Cells CalculationOptions | How to retrieve #DIV/0! error from workbook.CalculateFormula in Aspose.Cells | Disable IgnoreError in Aspose.Cells to get exception instead of error value | Save workbook with Excel error values after calculation using Aspose.Cells
// Tags: Aspose.Cells CalculationOptions IgnoreError false | Aspose.Cells CalculateFormula exception handling | C# Excel division by zero error capture | Aspose.Cells error value propagation | Saving workbook with Excel error values Aspose.Cells

using System;
using Aspose.Cells;

namespace AsposeCellsCalculationErrorDemo
{
    // The example creates a workbook, inserts formulas that cause a division‑by‑zero error, sets CalculationOptions.IgnoreError to false so Workbook.CalculateFormula throws an exception, catches and displays the error, then re‑enables IgnoreError to store Excel error values (#DIV/0!) in the cells and saves the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // 1. Create a new workbook and obtain the first worksheet.
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // 2. Populate some data.
            cells["A1"].PutValue(10);
            cells["A2"].PutValue(0); // Will be used for division by zero.

            // 3. Insert formulas that will cause calculation errors.
            //    a) Division by zero: =A1/A2
            //    b) Propagation of the error: =B1+1
            cells["B1"].Formula = "=A1/A2";   // Division by zero.
            cells["B2"].Formula = "=B1+1";    // B1 contains an error, propagates.

            // 4. Configure calculation options.
            //    Setting IgnoreError to false forces an exception on error.
            CalculationOptions calcOptions = new CalculationOptions
            {
                IgnoreError = false
            };

            // 5. Attempt to calculate all formulas and capture any errors.
            try
            {
                workbook.CalculateFormula(calcOptions);
                Console.WriteLine("All formulas calculated successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Calculation error captured:");
                Console.WriteLine(ex.Message);
            }

            // 6. Demonstrate that setting IgnoreError to true suppresses the exception.
            calcOptions.IgnoreError = true;

            try
            {
                workbook.CalculateFormula(calcOptions);

                // With IgnoreError = true, error results are stored as Excel error values.
                Console.WriteLine("\nWith IgnoreError = true:");
                Console.WriteLine($"B1 value: {cells["B1"].StringValue}"); // Expected #DIV/0!
                Console.WriteLine($"B2 value: {cells["B2"].StringValue}"); // Expected #DIV/0!
            }
            catch (Exception ex)
            {
                Console.WriteLine("Unexpected error when IgnoreError is true:");
                Console.WriteLine(ex.Message);
            }

            // 7. Save the workbook to verify the error values are stored.
            string outputPath = "CalculationErrorDemo.xlsx";
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error saving workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
