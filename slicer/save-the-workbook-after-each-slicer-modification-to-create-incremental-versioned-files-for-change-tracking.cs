using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;
using Aspose.Cells.Slicers;
using Aspose.Cells.Pivot;

namespace SlicerVersioningDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook with sample data, a table, a pivot table and a slicer
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Sample data
                cells["A1"].PutValue("Fruit");
                cells["B1"].PutValue("Year");
                cells["C1"].PutValue("Amount");

                string[] fruits = { "Apple", "Orange", "Banana", "Apple", "Orange", "Banana" };
                int[] years = { 2020, 2020, 2020, 2021, 2021, 2021 };
                int[] amounts = { 50, 70, 30, 60, 80, 40 };

                for (int i = 0; i < fruits.Length; i++)
                {
                    cells[i + 1, 0].PutValue(fruits[i]);   // Column A
                    cells[i + 1, 1].PutValue(years[i]);   // Column B
                    cells[i + 1, 2].PutValue(amounts[i]); // Column C
                }

                // Create a table from the data range
                int tableIndex = sheet.ListObjects.Add(0, 0, fruits.Length, 2, true);
                ListObject table = sheet.ListObjects[tableIndex];
                // The ListObject class does not expose a Name property; use DisplayName if needed.
                // table.DisplayName = "SalesData";

                // Add a pivot table based on the table
                int pivotIndex = sheet.PivotTables.Add("=SalesData", "E3", "SalesPivot");
                PivotTable pivot = sheet.PivotTables[pivotIndex];
                pivot.AddFieldToArea(PivotFieldType.Row, "Fruit");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;
                // Refresh data using the pivot cache (recommended over obsolete RefreshData)
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // Add a slicer linked to the pivot table for the "Fruit" field
                int slicerIndex = sheet.Slicers.Add(pivot, "Fruit", "G1");
                Slicer slicer = sheet.Slicers[slicerIndex];

                // Ensure the workbook reflects the initial state
                workbook.CalculateFormula();

                // -----------------------------------------------------------------
                // 2. Iterate over slicer cache items, modify selection, and save versions
                // -----------------------------------------------------------------
                SlicerCache slicerCache = slicer.SlicerCache;
                SlicerCacheItemCollection items = slicerCache.SlicerCacheItems;

                if (items == null || items.Count == 0)
                {
                    Console.WriteLine("No slicer cache items found. Exiting.");
                    return;
                }

                int version = 1;

                // Helper local function to save the current workbook state
                void SaveVersion(string suffix)
                {
                    string fileName = $"SlicerChange_Version_{version}_{suffix}.xlsx";
                    workbook.Save(fileName, SaveFormat.Xlsx);
                    Console.WriteLine($"Saved: {fileName}");
                    version++;
                }

                // Initial save (no changes)
                SaveVersion("Initial");

                // Loop through each slicer item, select it, refresh, and save
                for (int i = 0; i < items.Count; i++)
                {
                    // Deselect all items first
                    foreach (SlicerCacheItem itm in items)
                    {
                        itm.Selected = false;
                    }

                    // Select the current item
                    items[i].Selected = true;

                    // Refresh pivot tables and recalculate formulas to reflect slicer change
                    workbook.RefreshAll();
                    workbook.CalculateFormula();

                    // Save after selection
                    SaveVersion($"Select_{items[i].Value}");
                }

                // Now demonstrate deselecting each item (i.e., clearing selection)
                // First, clear all selections
                foreach (SlicerCacheItem itm in items)
                {
                    itm.Selected = false;
                }
                workbook.RefreshAll();
                workbook.CalculateFormula();
                SaveVersion("AllCleared");

                // Finally, select multiple items (first two) and save
                for (int i = 0; i < Math.Min(2, items.Count); i++)
                {
                    items[i].Selected = true;
                }
                workbook.RefreshAll();
                workbook.CalculateFormula();
                SaveVersion("FirstTwoSelected");

                Console.WriteLine("All versioned files have been created successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}