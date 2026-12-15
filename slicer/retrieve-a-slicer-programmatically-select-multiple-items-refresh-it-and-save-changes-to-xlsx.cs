// Title: Retrieve an Excel slicer, programmatically select multiple items, refresh the linked pivot table, and save the workbook with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# select multiple slicer items programmatically | Refresh pivot table after changing slicer selection using Aspose.Cells | Load existing XLSX, modify slicer cache items, and save with Aspose.Cells .NET | Set SlicerCacheItem.Selected for specific values in C# | Update Excel slicer selections and recalculate pivot data with Aspose.Cells
// Tags: Aspose.Cells slicer cache item selection C# | programmatic slicer item update XLSX | refresh pivot tables after slicer change Aspose.Cells | load and modify slicer in existing workbook .NET | save workbook with updated slicer selections Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Slicers;

namespace SlicerSelectionDemo
{
    // The example creates a workbook with sample data, adds a pivot table and a slicer linked to the Category field, saves it, then reloads the file, retrieves the slicer, clears existing selections, programmatically selects "Apple" and "Cherry" by setting SlicerCacheItem.Selected, refreshes all pivot tables to apply the slicer changes, and finally saves the modified workbook as a new XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the workbook that will be created/modified
            string inputPath = "SlicerDemo.xlsx";
            string outputPath = "SlicerDemo_Modified.xlsx";

            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook with sample data, a pivot table and a slicer
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Sample data
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Year");
                cells["C1"].PutValue("Amount");

                string[] categories = { "Apple", "Banana", "Cherry", "Date" };
                int[] years = { 2020, 2021 };
                int row = 1;
                foreach (var cat in categories)
                {
                    foreach (var yr in years)
                    {
                        cells[row, 0].PutValue(cat);
                        cells[row, 1].PutValue(yr);
                        cells[row, 2].PutValue(new Random().Next(50, 150));
                        row++;
                    }
                }

                // Create a pivot table based on the data range
                int pivotIdx = sheet.PivotTables.Add("A1:C9", "E3", "PivotTable1");
                PivotTable pivot = sheet.PivotTables[pivotIdx];
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;
                pivot.RefreshData();
                pivot.CalculateData();

                // Add a slicer linked to the "Category" field of the pivot table
                int slicerIdx = sheet.Slicers.Add(pivot, "Category", "G3");
                Slicer slicer = sheet.Slicers[slicerIdx];

                // Save the initial workbook (optional, just to have an input file)
                workbook.Save(inputPath, SaveFormat.Xlsx);

                // ---------------------------------------------------------------
                // 2. Load the workbook (simulating a scenario where the file already exists)
                // ---------------------------------------------------------------
                Workbook loadedWb = new Workbook(inputPath);
                Worksheet loadedSheet = loadedWb.Worksheets[0];

                // Retrieve the slicer (assume there is only one slicer on the sheet)
                Slicer targetSlicer = loadedSheet.Slicers[0];
                SlicerCache slicerCache = targetSlicer.SlicerCache;

                // ---------------------------------------------------------------
                // 3. Programmatically select multiple items in the slicer
                // ---------------------------------------------------------------
                // Example: select "Apple" and "Cherry"
                SlicerCacheItemCollection items = slicerCache.SlicerCacheItems;
                for (int i = 0; i < items.Count; i++)
                {
                    SlicerCacheItem item = items[i];
                    // Reset all selections first
                    item.Selected = false;

                    // Select desired items
                    if (item.Value == "Apple" || item.Value == "Cherry")
                    {
                        item.Selected = true;
                    }
                }

                // ---------------------------------------------------------------
                // 4. Refresh the workbook to apply slicer changes to the pivot table
                // ---------------------------------------------------------------
                // Refresh all pivot tables and slicers in the workbook
                loadedWb.RefreshAll();

                // ---------------------------------------------------------------
                // 5. Save the modified workbook
                // ---------------------------------------------------------------
                loadedWb.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
