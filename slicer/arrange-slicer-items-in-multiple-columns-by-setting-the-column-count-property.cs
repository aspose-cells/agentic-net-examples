using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Slicers;

namespace SlicerColumnsDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate sample data for the pivot table
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Product");
                cells["C1"].PutValue("Sales");

                cells["A2"].PutValue("Fruits");
                cells["B2"].PutValue("Apple");
                cells["C2"].PutValue(120);

                cells["A3"].PutValue("Fruits");
                cells["B3"].PutValue("Banana");
                cells["C3"].PutValue(80);

                cells["A4"].PutValue("Vegetables");
                cells["B4"].PutValue("Carrot");
                cells["C4"].PutValue(60);

                cells["A5"].PutValue("Vegetables");
                cells["B5"].PutValue("Broccoli");
                cells["C5"].PutValue(90);

                // Add a pivot table based on the data range using non‑obsolete overload
                PivotTableCreateOptions ptOptions = new PivotTableCreateOptions
                {
                    IsXlsClassic = true // Preserve classic behavior
                };
                // Destination cell E1 (row 0, column 4)
                PivotTable pivot = sheet.PivotTables.Add("A1:C5", 0, 4, ptOptions);

                // Configure pivot fields
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Row, "Product");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Refresh all pivot tables and calculate data
                workbook.RefreshAll();

                // Add a slicer linked to the "Category" field of the pivot table
                int slicerIndex = sheet.Slicers.Add(pivot, "Category", "CategorySlicer");
                Slicer slicer = sheet.Slicers[slicerIndex];

                // Set slicer visual properties using pixel‑based properties
                slicer.Caption = "Category";
                slicer.TopPixel = 200;
                slicer.LeftPixel = 20;
                slicer.WidthPixel = 200;
                slicer.HeightPixel = 150;

                // Arrange slicer items into multiple columns
                slicer.NumberOfColumns = 2;

                // Save the workbook
                string outputPath = "SlicerMultipleColumns.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}