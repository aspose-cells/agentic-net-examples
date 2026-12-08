// Title: Insert a SORT dynamic array formula in cell B2 and verify the spilled range using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells set SORT formula in B2 and read spilled values | verify dynamic array spill range after RefreshDynamicArrayFormulas in .NET | example of using SetDynamicArrayFormula for SORT function with Aspose.Cells | check sorted results of a dynamic array formula in Excel using Aspose.Cells C# | how to programmatically validate SORT function output in spilled cells with Aspose.Cells
// Tags: Aspose.Cells SetDynamicArrayFormula for SORT | C# dynamic array spill range verification | RefreshDynamicArrayFormulas method usage | validate SORT function output in Excel | programmatic insertion of Excel dynamic array formula

using System;
using Aspose.Cells;

// The C# example creates a workbook, fills column A with unsorted integers, inserts a SORT dynamic‑array formula into B2 via SetDynamicArrayFormula, refreshes the workbook to calculate the spill range, iterates through B2:B6 to confirm the sorted values 1, 2, 4, 5, 8, and saves the file as an Excel workbook.
class Program
{
    static void Main()
    {
        // Initialize a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];
        Cells cells = sheet.Cells;

        // Populate unsorted source data in column A (A2:A6)
        int[] sourceData = { 5, 2, 8, 1, 4 };
        for (int i = 0; i < sourceData.Length; i++)
        {
            cells[i + 1, 0].PutValue(sourceData[i]); // Row index is zero‑based; column A = 0
        }

        // Insert the SORT dynamic array formula into B2
        // The formula sorts the range A2:A6 in ascending order
        string sortFormula = "=SORT(A2:A6)";
        cells[1, 1].SetDynamicArrayFormula(sortFormula, new FormulaParseOptions(), true);

        // Refresh dynamic array formulas so that the spill range is calculated
        // Pass true to also calculate the values of the spilled cells
        workbook.RefreshDynamicArrayFormulas(true);

        // Expected sorted result
        int[] expectedSorted = { 1, 2, 4, 5, 8 };

        // Verify the spilled range (B2:B6) contains the expected sorted values
        bool allMatch = true;
        Console.WriteLine("Verifying spilled range for SORT formula:");
        for (int i = 0; i < expectedSorted.Length; i++)
        {
            Cell resultCell = cells[i + 1, 1]; // B column = index 1
            object valueObj = resultCell.Value;
            int actualValue = Convert.ToInt32(valueObj);
            Console.WriteLine($"B{ i + 2 } = {actualValue}");
            if (actualValue != expectedSorted[i])
            {
                allMatch = false;
                Console.WriteLine($"Mismatch at B{ i + 2 }: expected {expectedSorted[i]}, got {actualValue}");
            }
        }

        if (allMatch)
        {
            Console.WriteLine("Spill range verification succeeded: all values are correctly sorted.");
        }
        else
        {
            Console.WriteLine("Spill range verification failed.");
        }

        // Save the workbook to inspect the result manually if needed
        string outputPath = "SortDynamicArrayDemo.xlsx";
        workbook.Save(outputPath);
        Console.WriteLine($"Workbook saved to '{outputPath}'.");
    }
}
