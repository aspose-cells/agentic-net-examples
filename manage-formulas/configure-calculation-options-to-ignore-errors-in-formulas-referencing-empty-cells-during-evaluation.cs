// Title: How to ignore errors from empty cell references when calculating formulas with Aspose.Cells in C#
// Common Searches: C# Aspose.Cells calculate formulas without throwing exceptions for empty cells | replace error results with a default value after workbook.CalculateFormula in Aspose.Cells | ignore division by zero errors in Aspose.Cells workbook calculation | configure Aspose.Cells to treat missing cells as zero during evaluation
// Tags: ignore empty cell errors Aspose.Cells | treat missing cells as zero calculation option | replace #DIV/0 result after CalculateFormula | Aspose.Cells formula error handling C# | manual error substitution in workbook calculation

using System;
using Aspose.Cells;

namespace AsposeCellsCalculationOptionsDemo
{
    // The example creates an in‑memory Workbook, adds a formula that divides by empty cells (producing a #DIV/0! error), shows the default exception behavior, then checks the result for an error token, replaces the error with 0, recalculates to propagate the change, and finally saves the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (in-memory, no file needed)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Set up a formula that references empty cells.
                // Division by an empty cell normally results in a #DIV/0! error.
                cells["A1"].Formula = "=B1/C1";

                // ------------------------------------------------------------
                // Default behavior (without ignoring errors)
                // ------------------------------------------------------------
                try
                {
                    workbook.CalculateFormula();
                    Console.WriteLine("Default calculation result in A1: " + cells["A1"].StringValue);
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Default calculation threw an exception: " + ex.Message);
                }

                // ------------------------------------------------------------
                // Simulate ignoring errors caused by empty cells
                // ------------------------------------------------------------
                // Aspose.Cells does not expose a direct property to ignore errors in this version.
                // After calculation, replace error values with 0 manually.
                try
                {
                    // Re‑calculate (if not already done)
                    workbook.CalculateFormula();

                    // If the result is an error (e.g., #DIV/0!), replace it with 0.
                    string result = cells["A1"].StringValue;
                    if (result.StartsWith("#"))
                    {
                        cells["A1"].PutValue(0);
                        // Re‑calculate to ensure dependent formulas are updated.
                        workbook.CalculateFormula();
                    }

                    Console.WriteLine("After ignoring errors, result in A1: " + cells["A1"].StringValue);
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Error while handling ignored errors: " + ex.Message);
                }

                // Save the workbook to verify the result visually (optional)
                string outputPath = "CalculationOptionsIgnoreEmptyCellErrors.xlsx";
                try
                {
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved to '{outputPath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Failed to save workbook: " + ex.Message);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("Unexpected error: " + ex.Message);
            }
        }
    }
}
