using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Slicers;

namespace SlicerFontCustomization
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the output workbook
                const string outputPath = "SlicerFontCustomized.xlsx";

                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // 2. Populate sample data for a pivot table
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Product");
                cells["C1"].PutValue("Quantity");

                cells["A2"].PutValue("Fruits");
                cells["B2"].PutValue("Apple");
                cells["C2"].PutValue(10);

                cells["A3"].PutValue("Fruits");
                cells["B3"].PutValue("Banana");
                cells["C3"].PutValue(15);

                cells["A4"].PutValue("Vegetables");
                cells["B4"].PutValue("Carrot");
                cells["C4"].PutValue(8);

                cells["A5"].PutValue("Vegetables");
                cells["B5"].PutValue("Tomato");
                cells["C5"].PutValue(12);

                // 3. Create a pivot table based on the data
                PivotTableCreateOptions ptOptions = new PivotTableCreateOptions();
                PivotTable pivotTable = sheet.PivotTables.Add("A1:C5", 0, 4, ptOptions); // place at E1

                pivotTable.AddFieldToArea(PivotFieldType.Row, "Category");
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Product");
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Quantity");

                // Refresh data and calculate
                pivotTable.PivotCache.Refresh();
                pivotTable.CalculateData();

                // 4. Add a slicer linked to the "Category" field of the pivot table
                int slicerIndex = sheet.Slicers.Add(pivotTable, "Category", "CategorySlicer");
                Slicer slicer = sheet.Slicers[slicerIndex];

                // Position and size the slicer using pixel properties (recommended)
                slicer.TopPixel = 150;      // Top position in pixels
                slicer.LeftPixel = 400;     // Left position in pixels
                slicer.WidthPixel = 150;    // Width in pixels
                slicer.HeightPixel = 200;   // Height in pixels

                // 5. Customize slicer appearance
                // Direct font manipulation is not exposed; use a built‑in style that improves readability
                slicer.StyleType = SlicerStyleType.SlicerStyleDark2;

                // If future API adds font support, it could be set like:
                // slicer.Font = new Font("Calibri", 12, FontStyle.Regular);
                // slicer.FontColor = Color.Blue;

                // 6. Adjust the caption (visual appearance follows the slicer style)
                slicer.Caption = "Select Category";

                // 7. Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}