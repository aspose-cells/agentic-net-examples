// Title: C# function to check if an Aspose.Cells slicer has any selected items
// Common Searches: how to check if a slicer has any selected items using Aspose.Cells in C# | Aspose.Cells C# determine slicer selection state | C# code to detect selected slicer items in an Excel workbook with Aspose | verify whether an Aspose.Cells slicer contains selected items programmatically | using SlicerCacheItem.Selected to test slicer selection in C#
// Tags: Aspose.Cells slicer selection check | SlicerCacheItem.Selected property usage | programmatic slicer state evaluation C# | Excel slicer selection detection Aspose.Cells | pivot table slicer selection verification C#

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Slicers;

namespace SlicerSelectionCheck
{
    // Provides a C# helper method that iterates through a slicer's SlicerCacheItems and returns true if any item's Selected flag is set. The example creates a workbook, adds data, builds a pivot table, attaches a slicer, programmatically selects an item, calls the method to assess selection, outputs the result, and saves the file.
    class Program
    {
        /// <param name="slicer">The slicer to examine.</param>
        /// <returns>True when any SlicerCacheItem.Selected is true; otherwise false.</returns>
        static bool SlicerHasSelectedItems(Slicer slicer)
        {
            if (slicer == null) throw new ArgumentNullException(nameof(slicer));

            // Access the collection of items belonging to the slicer's cache.
            SlicerCacheItemCollection items = slicer.SlicerCache.SlicerCacheItems;

            // Iterate through the items and check the Selected flag.
            foreach (SlicerCacheItem item in items)
            {
                if (item.Selected)
                {
                    return true;
                }
            }

            return false;
        }

        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Create a workbook with sample data.
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Sample data (Category / Year / Amount)
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Year");
                cells["C1"].PutValue("Amount");

                string[] categories = { "Apple", "Banana", "Cherry", "Apple", "Banana", "Cherry" };
                int[] years = { 2020, 2020, 2020, 2021, 2021, 2021 };
                int[] amounts = { 50, 70, 90, 60, 80, 100 };

                for (int i = 0; i < categories.Length; i++)
                {
                    cells[i + 1, 0].PutValue(categories[i]);
                    cells[i + 1, 1].PutValue(years[i]);
                    cells[i + 1, 2].PutValue(amounts[i]);
                }

                // ------------------------------------------------------------
                // 2. Create a pivot table based on the data.
                // ------------------------------------------------------------
                PivotTableCollection pivots = sheet.PivotTables;
                int pivotIdx = pivots.Add("=Sheet1!A1:C7", "E3", "SalesPivot");
                PivotTable pivot = pivots[pivotIdx];
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");
                pivot.RefreshData();
                pivot.CalculateData();

                // ------------------------------------------------------------
                // 3. Add a slicer linked to the pivot table (field: Category).
                // ------------------------------------------------------------
                int slicerIdx = sheet.Slicers.Add(pivot, "Category", "G1");
                Slicer slicer = sheet.Slicers[slicerIdx];

                // ------------------------------------------------------------
                // 4. Programmatically select the first item in the slicer.
                // ------------------------------------------------------------
                SlicerCacheItemCollection cacheItems = slicer.SlicerCache.SlicerCacheItems;
                if (cacheItems.Count > 0)
                {
                    // Deselect all first (ensuring a clean state)
                    foreach (SlicerCacheItem itm in cacheItems)
                    {
                        itm.Selected = false;
                    }

                    // Select the first item
                    cacheItems[0].Selected = true;
                }

                // ------------------------------------------------------------
                // 5. Use the helper function to determine if any items are selected.
                // ------------------------------------------------------------
                bool anySelected = SlicerHasSelectedItems(slicer);
                Console.WriteLine($"Slicer \"{slicer.Name}\" has selected items: {anySelected}");

                // ------------------------------------------------------------
                // 6. Save the workbook (optional, for visual verification).
                // ------------------------------------------------------------
                workbook.Save("SlicerSelectionDemo.xlsx");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
