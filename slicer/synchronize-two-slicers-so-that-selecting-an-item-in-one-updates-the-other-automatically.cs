// Title: How to programmatically synchronize two Excel slicers linked to the same pivot table using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# synchronize slicer selections between two slicers | copy slicer filter from one slicer to another using Aspose.Cells API | update multiple slicers programmatically in an Excel workbook with Aspose.Cells | C# code to propagate slicer cache selection to another slicer in Aspose.Cells | link slicer selections across slicers in an Aspose.Cells pivot table
// Tags: Aspose.Cells slicer cache synchronization | C# programmatic slicer selection | Excel pivot table slicer manipulation with Aspose | synchronize multiple slicers Aspose.Cells | update slicer filters via code

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Slicers;

namespace SlicerSynchronizationDemo
{
    // The example creates a workbook, adds sample data, builds a pivot table, inserts two slicers bound to the same 'Category' field, selects the "Fruit" item in the first slicer, and then propagates that selection to the second slicer by iterating over the slicer caches. The synchronized slicers are saved in SynchronizedSlicers.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the output workbook
                const string outputPath = "SynchronizedSlicers.xlsx";

                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sample data for the pivot table
                //    A column – Category, B column – SubCategory, C column – Sales
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("SubCategory");
                sheet.Cells["C1"].PutValue("Sales");

                string[,] data = new string[,]
                {
                    { "Fruit", "Apple",  "120" },
                    { "Fruit", "Orange", "150" },
                    { "Fruit", "Banana", "90"  },
                    { "Vegetable", "Carrot", "80" },
                    { "Vegetable", "Tomato", "110"},
                    { "Vegetable", "Pepper", "70" }
                };

                for (int i = 0; i < data.GetLength(0); i++)
                {
                    sheet.Cells[i + 1, 0].PutValue(data[i, 0]); // Category
                    sheet.Cells[i + 1, 1].PutValue(data[i, 1]); // SubCategory
                    sheet.Cells[i + 1, 2].PutValue(Convert.ToDouble(data[i, 2])); // Sales
                }

                // 3. Create a pivot table based on the data range
                PivotTableCollection pivots = sheet.PivotTables;
                int pivotIndex = pivots.Add("=Sheet1!$A$1:$C$7", "E3", "SalesPivot");
                PivotTable pivot = pivots[pivotIndex];

                // Add fields to the pivot table
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Row, "SubCategory");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;
                pivot.RefreshData();
                pivot.CalculateData();

                // 4. Add two slicers that are both connected to the same pivot table
                //    Both slicers will filter the "Category" field.
                // Note: SlicerCollection.Add signature is (PivotTable pivot, string destCellName, string baseFieldName)
                int slicer1Idx = sheet.Slicers.Add(pivot, "G3", "Category");
                Slicer slicer1 = sheet.Slicers[slicer1Idx];

                int slicer2Idx = sheet.Slicers.Add(pivot, "M3", "Category");
                Slicer slicer2 = sheet.Slicers[slicer2Idx];

                // 5. Demonstrate synchronization:
                //    Select the "Fruit" item in slicer1 and propagate the selection to slicer2.
                SynchronizeSlicers(slicer1, slicer2, "Fruit");

                // 6. Save the workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }

        /// <param name="source">The slicer whose selection will be changed.</param>
        /// <param name="target">The slicer that will receive the same selection.</param>
        /// <param name="valueToSelect">The displayed value that should be selected.</param>
        private static void SynchronizeSlicers(Slicer source, Slicer target, string valueToSelect)
        {
            try
            {
                // Retrieve the slicer caches
                SlicerCache sourceCache = source.SlicerCache;
                SlicerCache targetCache = target.SlicerCache;

                // 1. Clear any previous selections in the source slicer
                foreach (SlicerCacheItem item in sourceCache.SlicerCacheItems)
                {
                    item.Selected = false;
                }

                // 2. Select the requested item in the source slicer
                bool found = false;
                foreach (SlicerCacheItem item in sourceCache.SlicerCacheItems)
                {
                    if (string.Equals(item.Value, valueToSelect, StringComparison.OrdinalIgnoreCase))
                    {
                        item.Selected = true;
                        found = true;
                        break;
                    }
                }

                if (!found)
                {
                    Console.WriteLine($"Value '{valueToSelect}' not found in source slicer. No synchronization performed.");
                    return;
                }

                // 3. Propagate the selection to the target slicer
                foreach (SlicerCacheItem targetItem in targetCache.SlicerCacheItems)
                {
                    targetItem.Selected = false; // Deselect all first
                }

                foreach (SlicerCacheItem sourceItem in sourceCache.SlicerCacheItems)
                {
                    if (sourceItem.Selected)
                    {
                        foreach (SlicerCacheItem targetItem in targetCache.SlicerCacheItems)
                        {
                            if (string.Equals(targetItem.Value, sourceItem.Value, StringComparison.OrdinalIgnoreCase))
                            {
                                targetItem.Selected = true;
                                break;
                            }
                        }
                    }
                }

                Console.WriteLine($"Slicers synchronized: '{valueToSelect}' is now selected in both slicers.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during slicer synchronization: {ex.Message}");
            }
        }
    }
}
