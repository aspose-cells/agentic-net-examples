// Title: Apply the UNIQUE dynamic array formula in column D and read spilled distinct values with Aspose.Cells for .NET
// Common Searches: C# code to set the UNIQUE function as a dynamic array formula with Aspose.Cells | how to spill distinct values from a range using SetDynamicArrayFormula in Aspose.Cells | refresh dynamic array formulas after applying UNIQUE in an Aspose.Cells workbook | read the results of a UNIQUE dynamic array formula from a worksheet using Aspose.Cells | populate column A with sample data and extract unique list in column D via Aspose.Cells
// Tags: SetDynamicArrayFormula with UNIQUE function | RefreshDynamicArrayFormulas method Aspose.Cells | spilled array extraction from worksheet | populate sample data column A Aspose.Cells | calculate distinct values Excel using Aspose.Cells | dynamic array formula handling in .NET

using System;
using Aspose.Cells;

namespace UniqueDynamicArrayDemo
{
    // The example creates a workbook, fills A2:A11 with duplicate strings, applies the =UNIQUE(A2:A11) formula to D2 as a dynamic array using SetDynamicArrayFormula, refreshes calculations with RefreshDynamicArrayFormulas, saves the file, and iterates over the spilled unique values in column D, outputting each to the console.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data in column A (including duplicates)
                string[] sampleData = new string[]
                {
                    "Apple", "Banana", "Apple", "Orange", "Banana",
                    "Grape", "Apple", "Grape", "Mango", "Orange"
                };

                for (int i = 0; i < sampleData.Length; i++)
                {
                    // Data starts at A2 (row index 1)
                    sheet.Cells[i + 1, 0].PutValue(sampleData[i]);
                }

                // Apply the UNIQUE dynamic array formula in column D starting at D2
                // Formula: =UNIQUE(A2:A11)
                // Use SetDynamicArrayFormula(string formula, FormulaParseOptions options, bool isArrayFormula)
                string uniqueFormula = "=UNIQUE(A2:A11)";
                FormulaParseOptions parseOptions = new FormulaParseOptions();
                // The formula is a dynamic array formula, so set isArrayFormula = true
                sheet.Cells[1, 3].SetDynamicArrayFormula(uniqueFormula, parseOptions, true);

                // Refresh dynamic array formulas and calculate their results
                // The 'true' flag tells Aspose.Cells to also calculate the formula values
                workbook.RefreshDynamicArrayFormulas(true);

                // Save the workbook to verify the result in Excel
                string outputPath = "UniqueDynamicArrayDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");

                // Output the spilled results from column D to the console
                Console.WriteLine("\nUnique values spilled into column D:");
                int row = 1; // Start at D2 (zero‑based row index 1)
                while (true)
                {
                    Cell cell = sheet.Cells[row, 3]; // Column D index = 3
                    if (cell == null || string.IsNullOrEmpty(cell.StringValue))
                    {
                        // Stop when an empty cell is encountered (end of spill range)
                        break;
                    }

                    Console.WriteLine($"D{row + 1}: {cell.StringValue}");
                    row++;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
