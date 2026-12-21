// Title: C# Aspose.Cells example: comparing Cell.Calculate with Workbook.CalculateFormula for formula consistency
// Common Searches: how to verify that Cell.Calculate returns the same value as Workbook.CalculateFormula in Aspose.Cells C# | Aspose.Cells C# compare individual cell calculation with full workbook calculation | detect mismatched formula results between Cell.Calculate and Workbook.CalculateFormula using Aspose.Cells | C# code to iterate over formula cells and use Cell.Calculate then Workbook.CalculateFormula | Aspose.Cells calculate formulas per cell versus whole workbook and check consistency
// Tags: cell.Calculate individual formula evaluation Aspose.Cells | workbook.CalculateFormula bulk formula calculation Aspose.Cells | formula result consistency check Aspose.Cells C# | compare single-cell and workbook-wide calculations Aspose.Cells | Aspose.Cells calculation options usage C#

using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace CellVsWorkbookCalculationComparison
{
    // The sample creates a workbook, fills numeric data, adds several formulas, and then calculates each formula cell individually with Cell.Calculate (using default CalculationOptions). It stores those results, runs Workbook.CalculateFormula to recalculate all formulas at once, and compares the two sets of values to identify any mismatches. Finally, it saves the workbook as an XLSX file, demonstrating how to ensure formula calculation parity between per‑cell and whole‑workbook operations in Aspose.Cells for C#.
    class Program
    {
        static void Main(string[] args)
        {
            // Initialize a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Populate some sample data
            sheet.Cells["A1"].PutValue(10);
            sheet.Cells["A2"].PutValue(20);
            sheet.Cells["A3"].PutValue(30);
            sheet.Cells["B1"].PutValue(5);
            sheet.Cells["B2"].PutValue(15);
            sheet.Cells["B3"].PutValue(25);

            // Add formulas that reference the data above
            sheet.Cells["C1"].Formula = "=A1+B1";               // 15
            sheet.Cells["C2"].Formula = "=SUM(A1:A3)";          // 60
            sheet.Cells["C3"].Formula = "=AVERAGE(B1:B3)";      // 15
            sheet.Cells["C4"].Formula = "=MAX(A1:A3,B1:B3)";    // 30
            sheet.Cells["C5"].Formula = "=IF(A1>5,\"Yes\",\"No\")"; // Yes

            // Store individual cell calculation results
            Dictionary<string, object> individualResults = new Dictionary<string, object>();

            Console.WriteLine("Calculating each formula cell individually using Cell.Calculate():");

            // Create default calculation options for Cell.Calculate (if needed)
            CalculationOptions calcOptions = new CalculationOptions();

            foreach (Cell cell in sheet.Cells)
            {
                if (cell.IsFormula)
                {
                    try
                    {
                        // Calculate the cell's formula directly.
                        // In some Aspose.Cells versions Calculate returns void, so we call it and then read the value.
                        cell.Calculate(calcOptions);
                        object result = cell.Value;

                        // Store the result using the cell's name (e.g., "C1")
                        individualResults[cell.Name] = result;

                        Console.WriteLine($"{cell.Name}: {result}");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error calculating cell {cell.Name}: {ex.Message}");
                    }
                }
            }

            // Now calculate all formulas in the workbook at once
            Console.WriteLine("\nCalculating all formulas in the workbook using Workbook.CalculateFormula():");
            try
            {
                // This method calculates every formula in the workbook
                workbook.CalculateFormula();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during workbook-wide calculation: {ex.Message}");
                return;
            }

            // Compare the results
            Console.WriteLine("\nComparing individual results with workbook-wide results:");
            bool allMatch = true;
            foreach (var kvp in individualResults)
            {
                string cellName = kvp.Key;
                object individualValue = kvp.Value;
                Cell cell = sheet.Cells[cellName];
                object workbookValue = cell.Value;

                // Use string representation for comparison to avoid type mismatches
                string indStr = individualValue?.ToString() ?? "null";
                string wbStr = workbookValue?.ToString() ?? "null";

                if (indStr != wbStr)
                {
                    allMatch = false;
                    Console.WriteLine($"Mismatch in {cellName}: Individual={indStr}, Workbook={wbStr}");
                }
                else
                {
                    Console.WriteLine($"Match in {cellName}: Value={indStr}");
                }
            }

            if (allMatch)
            {
                Console.WriteLine("\nAll formula calculations are consistent between Cell.Calculate and Workbook.CalculateFormula.");
            }
            else
            {
                Console.WriteLine("\nThere were inconsistencies detected. Review the mismatched cells above.");
            }

            // Optionally save the workbook to verify the calculated values visually
            try
            {
                string outputPath = "CellVsWorkbookCalculationResult.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}
