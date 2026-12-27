using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Slicers;
using Aspose.Cells.Pivot;
using Aspose.Cells.Tables;

namespace SlicerItemSelectionDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Paths (adjust as needed)
                string inputPath = "SampleWithSlicer.xlsx";
                string outputPath = "SampleWithSlicer_SelectionApplied.xlsx";

                // Ensure the input workbook exists; create a sample if it does not.
                if (!File.Exists(inputPath))
                {
                    CreateSampleWorkbookWithSlicer(inputPath);
                    Console.WriteLine($"Created sample workbook: {inputPath}");
                }

                // Load the workbook that contains the slicer.
                Workbook workbook = new Workbook(inputPath);
                Worksheet sheet = workbook.Worksheets[0];

                // Define the list of slicer item values that should be selected.
                List<string> itemsToSelect = new List<string> { "Apple", "Banana" };

                // Verify that at least one slicer exists on the worksheet.
                if (sheet.Slicers.Count == 0)
                {
                    Console.WriteLine("No slicers found on the worksheet.");
                    return;
                }

                // Get the first slicer (adjust index if you have multiple slicers).
                Slicer slicer = sheet.Slicers[0];
                SlicerCache cache = slicer.SlicerCache;

                // Iterate through all slicer cache items and set the Selected property.
                SlicerCacheItemCollection cacheItems = cache.SlicerCacheItems;
                for (int i = 0; i < cacheItems.Count; i++)
                {
                    SlicerCacheItem item = cacheItems[i];
                    // The Value property returns the label shown in the slicer.
                    if (itemsToSelect.Contains(item.Value))
                    {
                        item.Selected = true;
                        Console.WriteLine($"Selected slicer item: {item.Value}");
                    }
                    else
                    {
                        item.Selected = false;
                    }
                }

                // Save the workbook with the updated slicer selections.
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved with slicer selections applied: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }

        /// <summary>
        /// Creates a sample workbook containing data, a pivot table, and a slicer.
        /// The workbook is saved to the specified path.
        /// </summary>
        private static void CreateSampleWorkbookWithSlicer(string path)
        {
            try
            {
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                Cells cells = ws.Cells;

                // Sample data
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Value");
                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(120);
                cells["A3"].PutValue("Banana");
                cells["B3"].PutValue(150);
                cells["A4"].PutValue("Cherry");
                cells["B4"].PutValue(90);
                cells["A5"].PutValue("Apple");
                cells["B5"].PutValue(80);
                cells["A6"].PutValue("Banana");
                cells["B6"].PutValue(70);
                cells["A7"].PutValue("Cherry");
                cells["B7"].PutValue(60);

                // Create a table from the data range (A1:B7)
                int tableIdx = ws.ListObjects.Add(0, 0, 6, 1, true);
                ListObject table = ws.ListObjects[tableIdx];
                table.TableStyleType = TableStyleType.TableStyleMedium2;

                // Add a pivot table based on the table data
                // Using the newer overload to avoid deprecation warnings
                int pivotIdx = ws.PivotTables.Add("=Table1", 2, 4, "Pivot1");
                PivotTable pivot = ws.PivotTables[pivotIdx];
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Data, "Value");
                // Refresh the pivot cache
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // Add a slicer linked to the pivot table for the "Category" field
                int slicerIdx = ws.Slicers.Add(pivot, "Category", "Slicer_Category");
                // No need to set any selection here; it will be done later in Main.

                // Save the workbook
                wb.Save(path);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error creating sample workbook: {ex.Message}");
                throw;
            }
        }
    }
}