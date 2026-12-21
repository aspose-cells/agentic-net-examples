// Title: How to toggle Aspose.Cells slicer items in a PivotTable using C# and a database‑derived list
// Common Searches: C# Aspose.Cells set slicer item selected based on collection | programmatically filter slicer items in a PivotTable with Aspose.Cells | use Aspose.Cells to select specific slicer values from a database query | Aspose.Cells slicer cache item selection example in C# | toggle slicer selections in Excel workbook using Aspose.Cells API
// Tags: Aspose.Cells slicer cache item selection | C# toggle slicer items in PivotTable | Aspose.Cells select slicer values from list | Excel workbook slicer manipulation with Aspose.Cells | PivotTable slicer filtering using C#

using System;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Slicers;

namespace SlicerToggleDemo
{
    // The sample creates a workbook with fruit sales data, builds a PivotTable, adds a slicer linked to the Fruit field, retrieves a list of allowed fruit names (simulating a database query), iterates through the slicer's cache items and sets each item's Selected property according to the list, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare sample data workbook (you can replace this with loading an existing file)
                // -----------------------------------------------------------------
                string workbookPath = "SlicerToggleDemo.xlsx";

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Sample data: Fruit categories and sales
                cells["A1"].PutValue("Fruit");
                cells["B1"].PutValue("Sales");
                string[] fruits = { "Apple", "Banana", "Cherry", "Date", "Elderberry" };
                int[] sales = { 120, 80, 150, 60, 30 };
                for (int i = 0; i < fruits.Length; i++)
                {
                    cells[i + 1, 0].PutValue(fruits[i]);   // Column A
                    cells[i + 1, 1].PutValue(sales[i]);   // Column B
                }

                // -----------------------------------------------------------------
                // 2. Create a PivotTable based on the data
                // -----------------------------------------------------------------
                PivotTableCollection pivots = sheet.PivotTables;

                // Use the newer overload with PivotTableCreateOptions (returns a PivotTable object)
                PivotTableCreateOptions options = new PivotTableCreateOptions
                {
                    // Preserve classic behavior (equivalent to the obsolete overload)
                    IsXlsClassic = true
                };
                // D3 cell => column index 3, row index 2 (zero‑based)
                PivotTable pivot = pivots.Add("A1:B6", 2, 3, options);

                // Add fields to the pivot table
                pivot.AddFieldToArea(PivotFieldType.Row, "Fruit");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // Refresh data and calculate
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // -----------------------------------------------------------------
                // 3. Add a slicer linked to the PivotTable (field index 0 = Fruit)
                // -----------------------------------------------------------------
                // G2 cell => column index 6, row index 1 (zero‑based)
                int slicerIndex = sheet.Slicers.Add(pivot, 6, 1, "FruitSlicer");
                Slicer slicer = sheet.Slicers[slicerIndex];

                // -----------------------------------------------------------------
                // 4. Retrieve allowed fruit names (simulating a database query)
                // -----------------------------------------------------------------
                List<string> allowedFruits = GetAllowedFruitNames();

                // -----------------------------------------------------------------
                // 5. Toggle slicer items based on the allowed values
                // -----------------------------------------------------------------
                SlicerCache cache = slicer.SlicerCache;
                SlicerCacheItemCollection items = cache.SlicerCacheItems;

                Console.WriteLine("Toggling slicer items:");
                for (int i = 0; i < items.Count; i++)
                {
                    SlicerCacheItem item = items[i];
                    bool shouldSelect = allowedFruits.Contains(item.Value);
                    item.Selected = shouldSelect;
                    Console.WriteLine($"  Item '{item.Value}': Selected = {item.Selected}");
                }

                // -----------------------------------------------------------------
                // 6. Save the workbook
                // -----------------------------------------------------------------
                workbook.Save(workbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{workbookPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.ToString());
            }
        }

        private static List<string> GetAllowedFruitNames()
        {
            // In a real scenario, replace this with a database query.
            var result = new List<string> { "Apple", "Cherry", "Elderberry" };

            Console.WriteLine("Allowed fruit names retrieved from simulated data source:");
            foreach (var name in result)
            {
                Console.WriteLine($"  - {name}");
            }

            return result;
        }
    }
}
