// Title: How to clear all data fields from an Excel PivotTable using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# example to delete data fields from a PivotTable | programmatically clear pivot table values while keeping row and column labels in .NET | remove data fields from multiple PivotTables in a workbook using Aspose.Cells | convert an Excel PivotTable to a simple row/column summary with C# | refresh pivot after removing data fields with Aspose.Cells API
// Tags: Aspose.Cells clear pivot data fields | C# refresh pivot after clearing fields | iterate worksheets to find pivot tables Aspose | convert pivot to row column summary .NET | pivot table data fields removal example

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace RemovePivotDataFields
{
    // The C# program loads an Excel workbook, iterates through all worksheets to locate PivotTables, clears every DataField from each PivotTable, refreshes and recalculates the pivots, and saves the modified workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

            if (!System.IO.File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                using (Workbook workbook = new Workbook(inputPath))
                {
                    bool pivotFound = false;

                    // Iterate through all worksheets to locate a PivotTable
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        PivotTableCollection pivots = sheet.PivotTables;
                        if (pivots == null || pivots.Count == 0)
                            continue;

                        // Process each pivot table in the worksheet
                        for (int i = 0; i < pivots.Count; i++)
                        {
                            PivotTable pivot = pivots[i];
                            Console.WriteLine($"Processing PivotTable \"{pivot.Name}\" on sheet \"{sheet.Name}\".");

                            // Remove all data fields
                            if (pivot.DataFields != null && pivot.DataFields.Count > 0)
                            {
                                pivot.DataFields.Clear();
                                Console.WriteLine("All data fields have been removed.");
                            }
                            else
                            {
                                Console.WriteLine("PivotTable already has no data fields.");
                            }

                            // Refresh the pivot to reflect the changes
                            pivot.RefreshData();
                            // No need to call CalculateData because there are no data fields,
                            // but calling it does not cause harm.
                            pivot.CalculateData();

                            pivotFound = true;
                        }
                    }

                    if (!pivotFound)
                    {
                        Console.WriteLine("No PivotTable found in the workbook.");
                    }
                    else
                    {
                        // Save the modified workbook
                        workbook.Save(outputPath);
                        Console.WriteLine($"Workbook saved to \"{outputPath}\".");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
