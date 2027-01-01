using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Slicers;
using Aspose.Cells.Pivot;
using Aspose.Cells.Tables;

class Program
{
    static void Main()
    {
        try
        {
            // Path to the workbook that will be created
            const string outputPath = "SlicerResetDemo.xlsx";

            // ------------------------------------------------------------
            // 1. Create a workbook with sample data, a table, a pivot table
            //    and a slicer linked to the pivot table.
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Sample data
            cells["A1"].PutValue("Fruit");
            cells["B1"].PutValue("Year");
            cells["C1"].PutValue("Amount");

            string[] fruits = { "Apple", "Banana", "Cherry", "Apple", "Banana", "Cherry" };
            int[] years = { 2020, 2020, 2020, 2021, 2021, 2021 };
            int[] amounts = { 50, 70, 90, 60, 80, 100 };

            for (int i = 0; i < fruits.Length; i++)
            {
                cells[i + 1, 0].PutValue(fruits[i]);   // Column A
                cells[i + 1, 1].PutValue(years[i]);   // Column B
                cells[i + 1, 2].PutValue(amounts[i]); // Column C
            }

            // Create a table from the data range (A1:C7)
            int tableIndex = sheet.ListObjects.Add(0, 0, fruits.Length, 2, true);
            ListObject table = sheet.ListObjects[tableIndex];
            table.TableStyleType = TableStyleType.TableStyleMedium2;

            // Add a pivot table based on the data range (A1:C7)
            // Using an address string because ListObject.Range is not available.
            int pivotIndex = sheet.PivotTables.Add("A1:C7", "E3", "FruitPivot");
            PivotTable pivot = sheet.PivotTables[pivotIndex];
            pivot.AddFieldToArea(PivotFieldType.Row, "Fruit");
            pivot.AddFieldToArea(PivotFieldType.Column, "Year");
            pivot.AddFieldToArea(PivotFieldType.Data, "Amount");
            pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium10;

            // Refresh pivot data using the recommended API
            pivot.PivotCache.Refresh();
            pivot.CalculateData();

            // Add a slicer linked to the pivot table for the "Fruit" field
            int slicerIndex = sheet.Slicers.Add(pivot, "Fruit", "FruitSlicer");
            Slicer slicer = sheet.Slicers[slicerIndex];

            // ------------------------------------------------------------
            // 2. Demonstrate that some items are selected (optional)
            // ------------------------------------------------------------
            SlicerCacheItemCollection cacheItems = slicer.SlicerCache.SlicerCacheItems;

            // Deselect all items first
            foreach (SlicerCacheItem item in cacheItems)
            {
                item.Selected = false;
            }

            // Select "Apple" and "Banana" only
            foreach (SlicerCacheItem item in cacheItems)
            {
                if (item.Value == "Apple" || item.Value == "Banana")
                    item.Selected = true;
            }

            Console.WriteLine("Before reset: selected items count = " + CountSelectedItems(cacheItems));

            // ------------------------------------------------------------
            // 3. Clear all selected items to reset the slicer filter
            // ------------------------------------------------------------
            foreach (SlicerCacheItem item in cacheItems)
            {
                item.Selected = false;
            }

            Console.WriteLine("After reset: selected items count = " + CountSelectedItems(cacheItems));

            // Save the workbook (ensure the directory exists)
            string directory = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!Directory.Exists(directory))
                Directory.CreateDirectory(directory);

            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }

    // Helper method to count selected items in a slicer cache
    private static int CountSelectedItems(SlicerCacheItemCollection collection)
    {
        int count = 0;
        foreach (SlicerCacheItem item in collection)
        {
            if (item.Selected)
                count++;
        }
        return count;
    }
}