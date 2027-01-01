using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Slicers;

namespace SlicerStyleDemo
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

                // Populate sample data for a pivot table
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Product");
                sheet.Cells["C1"].PutValue("Quantity");

                sheet.Cells["A2"].PutValue("Fruits");
                sheet.Cells["B2"].PutValue("Apple");
                sheet.Cells["C2"].PutValue(10);

                sheet.Cells["A3"].PutValue("Fruits");
                sheet.Cells["B3"].PutValue("Banana");
                sheet.Cells["C3"].PutValue(15);

                sheet.Cells["A4"].PutValue("Vegetables");
                sheet.Cells["B4"].PutValue("Carrot");
                sheet.Cells["C4"].PutValue(20);

                sheet.Cells["A5"].PutValue("Vegetables");
                sheet.Cells["B5"].PutValue("Tomato");
                sheet.Cells["C5"].PutValue(12);

                // Add a pivot table using the non‑obsolete overload (returns a PivotTable object)
                PivotTableCreateOptions ptOptions = new PivotTableCreateOptions
                {
                    // Preserve classic behavior of the old overload
                    IsXlsClassic = true
                };
                // Destination cell E1 corresponds to row 0, column 4 (zero‑based indexes)
                PivotTable pivot = sheet.PivotTables.Add("A1:C5", 0, 4, ptOptions);

                // Configure the pivot table: Category as row, Product as column, Quantity as data
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Column, "Product");
                pivot.AddFieldToArea(PivotFieldType.Data, "Quantity");

                // Refresh data and calculate
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // Add a slicer linked to the "Category" field of the pivot table
                int slicerIndex = sheet.Slicers.Add(pivot, "Category", "CategorySlicer");
                Slicer slicer = sheet.Slicers[slicerIndex];

                // Apply the built‑in Light 1 style to the slicer
                slicer.StyleType = SlicerStyleType.SlicerStyleLight1;

                // Adjust slicer appearance using pixel‑based properties
                slicer.Caption = "Select Category";
                slicer.TopPixel = 150;      // Position from top (pixels)
                slicer.LeftPixel = 300;     // Position from left (pixels)
                slicer.WidthPixel = 200;
                slicer.HeightPixel = 120;
                slicer.NumberOfColumns = 1; // Single column layout

                // Save the workbook
                string outputPath = "SlicerStyleLight1Demo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the slicer style demo:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}