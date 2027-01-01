// Title: Refresh slicer cache and verify pivot table updates after adding new categories with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# add rows to source data and refresh slicer cache | Refresh slicer cache programmatically after inserting new categories in pivot table | Update pivot table and slicer after appending data using Aspose.Cells for .NET | C# example to verify slicer cache item count after data refresh in Aspose.Cells | How to use Workbook.Worksheets.RefreshAll to sync slicer with pivot in Aspose.Cells | Aspose.Cells slicer cache not reflecting new items until pivot refresh
// Tags: Aspose.Cells slicer cache synchronization | pivot table refresh Aspose.Cells C# | adding new categories to pivot data | Workbook.Worksheets.RefreshAll example | verify slicer cache item count

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Slicers;

namespace SlicerCacheRefreshDemo
{
    // The sample creates a workbook, builds a pivot table, adds a slicer linked to the Category field, appends new category rows, refreshes the pivot and worksheet caches, confirms that the slicer cache and pivot row field counts include the new items, and saves the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and add sample data
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Year");
                cells["C1"].PutValue("Amount");

                // Initial data (Category A and B only)
                string[,] initialData = new string[,]
                {
                    { "A", "2020", "100" },
                    { "A", "2021", "150" },
                    { "B", "2020", "200" },
                    { "B", "2021", "250" }
                };

                for (int i = 0; i < initialData.GetLength(0); i++)
                {
                    int row = i + 2; // start from row 2 (A2)
                    cells[$"A{row}"].PutValue(initialData[i, 0]);
                    cells[$"B{row}"].PutValue(initialData[i, 1]);
                    cells[$"C{row}"].PutValue(initialData[i, 2]);
                }

                // ------------------------------------------------------------
                // 2. Create a pivot table based on the data range
                // ------------------------------------------------------------
                // Data range is A1:C5 (including header)
                int pivotIndex = sheet.PivotTables.Add("=Sheet1!A1:C5", "E3", "SalesPivot");
                PivotTable pivot = sheet.PivotTables[pivotIndex];

                // Add fields: Category as Row, Year as Column, Amount as Data
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

                // Refresh and calculate the pivot table so it shows initial data
                pivot.RefreshData();
                pivot.CalculateData();

                // ------------------------------------------------------------
                // 3. Add a slicer linked to the "Category" field of the pivot table
                // ------------------------------------------------------------
                // Note: The correct parameter order is (pivot, destination cell, field name)
                int slicerIndex = sheet.Slicers.Add(pivot, "G1", "Category");
                Slicer slicer = sheet.Slicers[slicerIndex];
                SlicerCache slicerCache = slicer.SlicerCache;

                Console.WriteLine("=== Initial State ===");
                Console.WriteLine($"Slicer Cache Items Count : {slicerCache.SlicerCacheItems.Count}");
                Console.WriteLine($"Pivot Table Row Field Count (Category items) : {pivot.RowFields[0].ItemCount}");
                Console.WriteLine();

                // ------------------------------------------------------------
                // 4. Add new items to the underlying data source (new categories)
                // ------------------------------------------------------------
                // Append rows with new categories "C" and "D"
                int startRow = 6; // after the existing 4 data rows (row 2-5)
                string[,] newData = new string[,]
                {
                    { "C", "2020", "300" },
                    { "C", "2021", "350" },
                    { "D", "2020", "400" },
                    { "D", "2021", "450" }
                };

                for (int i = 0; i < newData.GetLength(0); i++)
                {
                    int row = startRow + i;
                    cells[$"A{row}"].PutValue(newData[i, 0]);
                    cells[$"B{row}"].PutValue(newData[i, 1]);
                    cells[$"C{row}"].PutValue(newData[i, 2]);
                }

                // ------------------------------------------------------------
                // 5. Refresh the pivot cache (which also updates the slicer cache)
                // ------------------------------------------------------------
                pivot.RefreshData();
                pivot.CalculateData();

                // Refresh all worksheets to ensure slicer cache is updated
                workbook.Worksheets.RefreshAll();

                // ------------------------------------------------------------
                // 6. Verify that the slicer cache now contains the new items
                // ------------------------------------------------------------
                Console.WriteLine("=== After Adding New Items and Refresh ===");
                Console.WriteLine($"Slicer Cache Items Count : {slicerCache.SlicerCacheItems.Count}");
                Console.WriteLine($"Pivot Table Row Field Count (Category items) : {pivot.RowFields[0].ItemCount}");

                // List the slicer cache items to demonstrate they include the new categories
                Console.WriteLine("\nSlicer Cache Items:");
                for (int i = 0; i < slicerCache.SlicerCacheItems.Count; i++)
                {
                    SlicerCacheItem item = slicerCache.SlicerCacheItems[i];
                    Console.WriteLine($"  Item {i + 1}: Value = {item.Value}, Selected = {item.Selected}");
                }

                // ------------------------------------------------------------
                // 7. Save the workbook for visual inspection (optional)
                // ------------------------------------------------------------
                string outFile = "SlicerCacheRefreshDemo.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to '{outFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
