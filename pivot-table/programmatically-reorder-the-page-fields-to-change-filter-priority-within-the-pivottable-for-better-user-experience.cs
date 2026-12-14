// Title: Programmatically reorder PivotTable page fields to change filter priority with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# reorder pivot table report filters programmatically | how to move the first page field to the last position in a PivotTable using Aspose.Cells | change filter priority of a PivotTable via Aspose.Cells API | clear all pivot filters after reordering page fields with Aspose.Cells
// Tags: Aspose.Cells reorder pivot page fields | Aspose.Cells change pivot filter priority | Aspose.Cells clear pivot filters C# | Aspose.Cells refresh pivot data after field reorder

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotPageFieldReorderDemo
{
    // The example loads an existing workbook, accesses the first PivotTable, displays its current page (report filter) fields, moves the first page field to the end of the collection using its BaseIndex, clears all filters, refreshes and recalculates the pivot, and saves the workbook with the updated filter priority.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source workbook that already contains a pivot table.
            // The workbook must have at least one page field (report filter) defined.
            const string sourcePath = "InputPivot.xlsx";
            const string resultPath = "ReorderedPivot.xlsx";

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(sourcePath);
                Worksheet sheet = workbook.Worksheets[0];

                // Assume the first pivot table on the sheet is the target.
                if (sheet.PivotTables.Count == 0)
                {
                    Console.WriteLine("No pivot tables found on the first worksheet.");
                    return;
                }

                PivotTable pivot = sheet.PivotTables[0];
                Console.WriteLine($"Pivot Table Name: {pivot.Name}");

                // ------------------------------------------------------------
                // 1. Display current page‑field order (filter priority)
                // ------------------------------------------------------------
                Console.WriteLine("\nCurrent Page Fields (Filter Priority):");
                for (int i = 0; i < pivot.PageFields.Count; i++)
                {
                    PivotField pf = pivot.PageFields[i];
                    Console.WriteLine($"  [{i}] {pf.Name}");
                }

                // ------------------------------------------------------------
                // 2. Reorder page fields – move the first page field to the end
                // ------------------------------------------------------------
                if (pivot.PageFields.Count > 1)
                {
                    // Store the first field's base index (the index in the source data).
                    int firstBaseIndex = pivot.PageFields[0].BaseIndex;

                    // Remove the first field from the collection.
                    pivot.PageFields.RemoveAt(0);

                    // Add it back – AddByBaseIndex appends to the end of the collection.
                    pivot.PageFields.AddByBaseIndex(firstBaseIndex);

                    Console.WriteLine("\nPage fields reordered: first field moved to the last position.");
                }
                else
                {
                    Console.WriteLine("\nNot enough page fields to demonstrate reordering.");
                }

                // ------------------------------------------------------------
                // 3. Verify the new order
                // ------------------------------------------------------------
                Console.WriteLine("\nNew Page Fields (Filter Priority):");
                for (int i = 0; i < pivot.PageFields.Count; i++)
                {
                    PivotField pf = pivot.PageFields[i];
                    Console.WriteLine($"  [{i}] {pf.Name}");
                }

                // ------------------------------------------------------------
                // 4. (Optional) Clear all existing filters – useful when changing priority
                // ------------------------------------------------------------
                pivot.ClearFilters();
                Console.WriteLine("\nAll filters cleared from the pivot table.");

                // Refresh and recalculate the pivot table to apply changes.
                pivot.RefreshData();
                pivot.CalculateData();

                // Save the modified workbook.
                workbook.Save(resultPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to '{resultPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
