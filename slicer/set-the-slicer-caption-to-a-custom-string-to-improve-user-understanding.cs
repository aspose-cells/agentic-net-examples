using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Slicers;

namespace SlicerCaptionDemo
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

                // Populate sample data for the pivot table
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
                sheet.Cells["C4"].PutValue(8);

                sheet.Cells["A5"].PutValue("Vegetables");
                sheet.Cells["B5"].PutValue("Tomato");
                sheet.Cells["C5"].PutValue(12);

                // Define the data range for the pivot table
                string dataRange = "A1:C5";

                // Add a pivot table to the worksheet (placed at E1)
                int pivotIndex = sheet.PivotTables.Add(dataRange, "E1", "PivotTable1");
                PivotTable pivotTable = sheet.PivotTables[pivotIndex];

                // Configure the pivot table: Category as row field, Quantity as data field
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Category");
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Quantity");

                // Refresh and calculate the pivot table using the updated API
                pivotTable.PivotCache.Refresh();
                pivotTable.CalculateData();

                // Add a slicer linked to the "Category" field of the pivot table
                int slicerIndex = sheet.Slicers.Add(pivotTable, "Category", "G1");
                Slicer slicer = sheet.Slicers[slicerIndex];

                // Set a custom caption for the slicer
                slicer.Caption = "Select Product Category";

                // Optional: adjust visual properties (obsolete properties are still functional)
                slicer.TopPixel = 50;
                slicer.LeftPixel = 300;
                slicer.WidthPixel = 200;
                slicer.HeightPixel = 150;
                slicer.NumberOfColumns = 1; // single column layout

                // Save the workbook to a file
                string outputPath = Path.Combine(Environment.CurrentDirectory, "SlicerCaptionDemo.xlsx");
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
                Console.WriteLine($"Slicer caption set to: \"{slicer.Caption}\"");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while creating the slicer:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}