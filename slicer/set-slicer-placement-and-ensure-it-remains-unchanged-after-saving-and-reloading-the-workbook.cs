using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Slicers;

namespace SlicerPlacementDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            const string filePath = "SlicerPlacementDemo.xlsx";

            try
            {
                // -------------------------------------------------
                // 1. Create a workbook and populate it with data
                // -------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Sample data for a pivot table
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Product");
                cells["C1"].PutValue("Quantity");

                cells["A2"].PutValue("Fruit");
                cells["B2"].PutValue("Apple");
                cells["C2"].PutValue(10);

                cells["A3"].PutValue("Fruit");
                cells["B3"].PutValue("Banana");
                cells["C3"].PutValue(15);

                cells["A4"].PutValue("Vegetable");
                cells["B4"].PutValue("Carrot");
                cells["C4"].PutValue(8);

                cells["A5"].PutValue("Vegetable");
                cells["B5"].PutValue("Tomato");
                cells["C5"].PutValue(12);

                // -------------------------------------------------
                // 2. Add a pivot table based on the data range
                // -------------------------------------------------
                // Data range: A1:C5, destination for pivot table: E1
                int pivotIndex = sheet.PivotTables.Add("A1:C5", "E1", "PivotTable1");
                PivotTable pivot = sheet.PivotTables[pivotIndex];

                // Add fields to the pivot table
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Row, "Product");
                pivot.AddFieldToArea(PivotFieldType.Data, "Quantity");
                // By default data is shown in columns, so no need to set DataOnRows

                // Refresh to calculate the pivot (use updated API)
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // -------------------------------------------------
                // 3. Add a slicer linked to the pivot table
                // -------------------------------------------------
                int slicerIndex = sheet.Slicers.Add(pivot, "Category", "CategorySlicer");
                Slicer slicer = sheet.Slicers[slicerIndex];

                // -------------------------------------------------
                // 4. Set slicer placement (position, size, columns)
                // -------------------------------------------------
                slicer.TopPixel = 100;      // distance from top of the worksheet (in pixels)
                slicer.LeftPixel = 300;     // distance from left of the worksheet (in pixels)
                slicer.HeightPixel = 150;   // height in pixels
                slicer.WidthPixel = 200;    // width in pixels
                slicer.NumberOfColumns = 2; // display items in two columns
                slicer.StyleType = SlicerStyleType.SlicerStyleLight2; // optional style

                // -------------------------------------------------
                // 5. Save the workbook
                // -------------------------------------------------
                workbook.Save(filePath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{filePath}'.");

                // -------------------------------------------------
                // 6. Reload the workbook and verify slicer placement
                // -------------------------------------------------
                if (!File.Exists(filePath))
                {
                    Console.WriteLine($"ERROR: File '{filePath}' not found after saving.");
                    return;
                }

                Workbook loadedWorkbook = new Workbook(filePath);
                Worksheet loadedSheet = loadedWorkbook.Worksheets[0];

                // The slicer we added is the only slicer in the sheet, retrieve it
                if (loadedSheet.Slicers.Count == 0)
                {
                    Console.WriteLine("ERROR: No slicer found after reloading the workbook.");
                    return;
                }

                Slicer loadedSlicer = loadedSheet.Slicers[0];

                // Compare each property with the original values
                bool placementUnchanged =
                    loadedSlicer.TopPixel == slicer.TopPixel &&
                    loadedSlicer.LeftPixel == slicer.LeftPixel &&
                    loadedSlicer.HeightPixel == slicer.HeightPixel &&
                    loadedSlicer.WidthPixel == slicer.WidthPixel &&
                    loadedSlicer.NumberOfColumns == slicer.NumberOfColumns &&
                    loadedSlicer.StyleType == slicer.StyleType;

                Console.WriteLine("\n--- Slicer Placement Verification ---");
                Console.WriteLine($"TopPixel          : Expected={slicer.TopPixel}, Actual={loadedSlicer.TopPixel}");
                Console.WriteLine($"LeftPixel         : Expected={slicer.LeftPixel}, Actual={loadedSlicer.LeftPixel}");
                Console.WriteLine($"HeightPixel       : Expected={slicer.HeightPixel}, Actual={loadedSlicer.HeightPixel}");
                Console.WriteLine($"WidthPixel        : Expected={slicer.WidthPixel}, Actual={loadedSlicer.WidthPixel}");
                Console.WriteLine($"NumberOfColumns   : Expected={slicer.NumberOfColumns}, Actual={loadedSlicer.NumberOfColumns}");
                Console.WriteLine($"StyleType         : Expected={slicer.StyleType}, Actual={loadedSlicer.StyleType}");
                Console.WriteLine($"Placement unchanged after reload: {(placementUnchanged ? "YES" : "NO")}");

                // Keep console window open when run outside of IDE
                Console.WriteLine("\nPress any key to exit...");
                Console.ReadKey();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}