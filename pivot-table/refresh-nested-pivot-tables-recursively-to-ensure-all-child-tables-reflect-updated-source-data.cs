// Title: Recursively refresh nested pivot tables in an Excel workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# refresh nested pivot tables after source data change | Recursively update dependent pivot tables in an Excel file with Aspose.Cells .NET | How to use RefreshData and CalculateData for child pivot tables in C# | GetDependentPivotTables example for cascading pivot refresh in Aspose.Cells | Prevent infinite loop when refreshing multiple pivot tables with Aspose.Cells
// Tags: recursive pivot table refresh Aspose.Cells | GetDependentPivotTables Aspose.Cells .NET | RefreshData CalculateData methods | nested pivot tables Excel C# | avoid infinite loop pivot refresh

using System;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace RefreshNestedPivotTables
{
    // The sample loads an Excel workbook, optionally modifies a numeric cell to simulate data changes, then iterates through all worksheets to refresh each pivot table. It tracks processed pivots with a HashSet, calls RefreshData and CalculateData on each table, and recursively refreshes any dependent (child) pivots obtained via GetDependentPivotTables, preventing infinite loops. The updated workbook is saved as a new file.
    class Program
    {
        // Keeps track of pivot tables that have already been processed to avoid infinite loops.
        private static readonly HashSet<string> ProcessedPivots = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        static void Main(string[] args)
        {
            // Path to the input workbook. Adjust as needed.
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            // Load the workbook.
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook '{inputPath}': {ex.Message}");
                return;
            }

            // OPTIONAL: Simulate a change in the source data to demonstrate refresh.
            // Here we simply increment the first numeric cell we find.
            try
            {
                Worksheet dataSheet = workbook.Worksheets[0];
                Cells cells = dataSheet.Cells;
                // Find first numeric cell.
                for (int row = 0; row < cells.MaxDataRow + 1; row++)
                {
                    for (int col = 0; col < cells.MaxDataColumn + 1; col++)
                    {
                        if (cells[row, col].Type == CellValueType.IsNumeric)
                        {
                            double current = cells[row, col].DoubleValue;
                            cells[row, col].PutValue(current + 1);
                            Console.WriteLine($"Updated source data at {cells[row, col].Name}: {current} -> {current + 1}");
                            row = cells.MaxDataRow + 1; // break outer loops
                            break;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while modifying source data: {ex.Message}");
            }

            // Refresh all pivot tables, ensuring child tables are also refreshed.
            try
            {
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    PivotTableCollection pivots = sheet.PivotTables;
                    for (int i = 0; i < pivots.Count; i++)
                    {
                        PivotTable pivot = pivots[i];
                        // Start recursion only if this pivot hasn't been processed yet.
                        if (!ProcessedPivots.Contains(pivot.Name))
                        {
                            RefreshPivotAndChildren(pivot);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during pivot refresh: {ex.Message}");
                return;
            }

            // Save the updated workbook.
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }

        /// <param name="pivot">The pivot table to refresh.</param>
        private static void RefreshPivotAndChildren(PivotTable pivot)
        {
            if (pivot == null)
                return;

            if (ProcessedPivots.Contains(pivot.Name))
                return; // Already processed.

            Console.WriteLine($"Refreshing PivotTable: {pivot.Name}");

            // Refresh the data source for this pivot table.
            try
            {
                pivot.RefreshData();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"  RefreshData failed for '{pivot.Name}': {ex.Message}");
            }

            // Recalculate the pivot table.
            try
            {
                pivot.CalculateData();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"  CalculateData failed for '{pivot.Name}': {ex.Message}");
            }

            // Mark as processed.
            ProcessedPivots.Add(pivot.Name);

            // Recursively process dependent pivot tables.
            try
            {
                // GetDependentPivotTables is the recommended method (replaces the obsolete GetChildren).
                PivotTable[] dependentPivots = pivot.GetDependentPivotTables();
                if (dependentPivots != null && dependentPivots.Length > 0)
                {
                    foreach (PivotTable child in dependentPivots)
                    {
                        RefreshPivotAndChildren(child);
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"  Retrieving dependent pivots failed for '{pivot.Name}': {ex.Message}");
            }
        }
    }
}
