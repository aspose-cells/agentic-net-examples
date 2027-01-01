// Title: Suppress #DIV/0! errors by enabling CalculationOptions.IgnoreError in Aspose.Cells for .NET
// Common Searches: Aspose.Cells ignore division by zero error during formula calculation in C# | Set CalculationOptions.IgnoreError to true for Excel workbook evaluation with Aspose.Cells | C# example to calculate formulas without #DIV/0! using Aspose.Cells CalculationOptions | Suppress #DIV/0! result when recalculating a workbook with Aspose.Cells .NET API | How to handle formula errors with CalculationOptions in Aspose.Cells
// Tags: CalculationOptions.IgnoreError property | ignore #DIV/0 error Aspose.Cells | Excel formula evaluation with error suppression | C# workbook recalculation ignoring errors | Aspose.Cells calculation options example

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsCalculationOptionsDemo
{
    // The sample creates a workbook, places 10 in A1 and 0 in A2, sets B1 to the formula =A1/A2, calculates with default options (showing #DIV/0!), then configures CalculationOptions.IgnoreError = true, recalculates to suppress the error, and saves the file as DivisionByZero_IgnoredError.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate some data
                cells["A1"].PutValue(10);   // Numerator
                cells["A2"].PutValue(0);    // Denominator (will cause division by zero)

                // Formula that would normally raise a #DIV/0! error
                cells["B1"].Formula = "=A1/A2";

                // -------------------------------------------------
                // 1) Calculate without ignoring errors (default behavior)
                // -------------------------------------------------
                workbook.CalculateFormula(); // uses default CalculationOptions (IgnoreError = false)

                Console.WriteLine("Result without ignoring errors:");
                Console.WriteLine($"B1 Formula: {cells["B1"].Formula}");
                Console.WriteLine($"B1 Value : {cells["B1"].StringValue}"); // Expected: #DIV/0!

                // -------------------------------------------------
                // 2) Calculate with CalculationOptions.IgnoreError = true
                // -------------------------------------------------
                // Create a CalculationOptions instance and set IgnoreError to true
                CalculationOptions calcOptions = new CalculationOptions
                {
                    IgnoreError = true
                };

                // Recalculate using the custom options
                workbook.CalculateFormula(calcOptions);

                Console.WriteLine("\nResult with IgnoreError = true:");
                Console.WriteLine($"B1 Formula: {cells["B1"].Formula}");
                Console.WriteLine($"B1 Value : {cells["B1"].StringValue}"); // Expected: 0 (or empty) instead of #DIV/0!

                // Save the workbook to verify the stored values
                string outputPath = "DivisionByZero_IgnoredError.xlsx";

                // Ensure the directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
