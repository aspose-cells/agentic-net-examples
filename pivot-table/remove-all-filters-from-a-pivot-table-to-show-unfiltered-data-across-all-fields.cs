// Title: Remove all filters from an Excel pivot table programmatically with Aspose.Cells for .NET (C#)
// Common Searches: C# code to clear row, column, and page filters in an Excel pivot table using Aspose.Cells | Aspose.Cells how to reset ShowAllItems for all pivot fields | Programmatically remove page field selection from a pivot table with Aspose.Cells .NET | Refresh pivot cache after clearing filters with Aspose.Cells in C# | Unfilter an Excel pivot table and recalculate data using Aspose.Cells library
// Tags: Aspose.Cells clear pivot table filters | Aspose.Cells ShowAllItems property usage | Aspose.Cells refresh pivot cache | Aspose.Cells reset pivot page field selection | Aspose.Cells unfiltered pivot data export

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace RemovePivotFilters
{
    // The example loads an Excel workbook, accesses the first worksheet's pivot table, sets ShowAllItems = true for all row, column, and page fields, resets each page field's CurrentPageItem to -1, refreshes the pivot cache, recalculates the pivot data, and saves the workbook, resulting in a pivot table with all filters removed.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input and output Excel files.
            // Adjust these paths as needed for your environment.
            string inputPath = "input.xlsx";
            string outputPath = "output_unfiltered.xlsx";

            try
            {
                // Verify that the input file exists to avoid FileNotFoundException.
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file not found: '{inputPath}'.");
                    return;
                }

                // Load the workbook that contains the pivot table.
                Workbook workbook = new Workbook(inputPath);

                // Assume the pivot table is on the first worksheet.
                Worksheet worksheet = workbook.Worksheets[0];

                // Ensure there is at least one pivot table.
                if (worksheet.PivotTables.Count == 0)
                {
                    Console.WriteLine("No pivot tables found on the first worksheet.");
                    return;
                }

                // Get the first pivot table (you can modify this to target a specific one by name).
                PivotTable pivot = worksheet.PivotTables[0];

                // Helper method to clear filters for a given collection of fields.
                void ClearFilters(PivotFieldCollection fields)
                {
                    foreach (PivotField field in fields)
                    {
                        // ShowAllItems removes any item‑level filters (including label filters, value filters, etc.).
                        field.ShowAllItems = true;
                    }
                }

                // Clear filters from Row, Column, and Page fields.
                ClearFilters(pivot.RowFields);
                ClearFilters(pivot.ColumnFields);
                ClearFilters(pivot.PageFields);

                // For page fields also reset the selected page item.
                foreach (PivotField pageField in pivot.PageFields)
                {
                    pageField.CurrentPageItem = -1; // -1 means no specific page is selected.
                }

                // Refresh the pivot cache and recalculate the pivot data to reflect the cleared filters.
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // Save the modified workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"All filters removed. Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
