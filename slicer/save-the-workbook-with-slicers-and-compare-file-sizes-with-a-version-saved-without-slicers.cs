using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;   // Required for ListObject class
using Aspose.Cells.Pivot;    // Required for PivotTable classes
using Aspose.Cells.Slicers;  // Required for Slicer class

class Program
{
    static void Main()
    {
        try
        {
            // Paths for the output files
            string withoutSlicerPath = "WorkbookWithoutSlicer.xlsx";
            string withSlicerPath = "WorkbookWithSlicer.xlsx";

            // -------------------------------------------------
            // 1. Create a workbook and populate it with data
            // -------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Fill sample data (Category and Amount)
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["B1"].PutValue("Amount");
            sheet.Cells["A2"].PutValue("Fruit");
            sheet.Cells["B2"].PutValue(120);
            sheet.Cells["A3"].PutValue("Vegetable");
            sheet.Cells["B3"].PutValue(80);
            sheet.Cells["A4"].PutValue("Beverage");
            sheet.Cells["B4"].PutValue(150);
            sheet.Cells["A5"].PutValue("Snack");
            sheet.Cells["B5"].PutValue(60);

            // -------------------------------------------------
            // 2. Convert the range into a Table (ListObject)
            // -------------------------------------------------
            // Add a ListObject that covers A1:B5 (including headers)
            int listObjectIndex = sheet.ListObjects.Add(0, 0, 4, 1, true);
            ListObject table = sheet.ListObjects[listObjectIndex];
            // The Name property is not available in this version; skip setting it.

            // -------------------------------------------------
            // 3. Save the workbook *without* slicers
            // -------------------------------------------------
            workbook.Save(withoutSlicerPath, SaveFormat.Xlsx);
            Console.WriteLine($"Saved workbook without slicer to '{withoutSlicerPath}'.");

            // -------------------------------------------------
            // 4. Add a PivotTable (required for slicer) and a slicer linked to the "Category" field
            // -------------------------------------------------
            // Create a PivotTable based on the same data range (placed at E1)
            int pivotIndex = sheet.PivotTables.Add("A1:B5", 0, 4, "SalesPivot");
            PivotTable pivotTable = sheet.PivotTables[pivotIndex];

            // Add "Category" as a row field (column index 0)
            pivotTable.AddFieldToArea(PivotFieldType.Row, 0);
            // Add "Amount" as a data field (column index 1)
            pivotTable.AddFieldToArea(PivotFieldType.Data, 1);

            // Add a slicer for the "Category" field of the pivot table
            int slicerIndex = sheet.Slicers.Add(pivotTable, 0, 3, "CategorySlicer");
            Slicer slicer = sheet.Slicers[slicerIndex];
            // Adjust size if desired
            slicer.Width = 150;
            slicer.Height = 200;

            // -------------------------------------------------
            // 5. Save the workbook *with* slicers
            // -------------------------------------------------
            workbook.Save(withSlicerPath, SaveFormat.Xlsx);
            Console.WriteLine($"Saved workbook with slicer to '{withSlicerPath}'.");

            // -------------------------------------------------
            // 6. Compare file sizes
            // -------------------------------------------------
            long sizeWithoutSlicer = new FileInfo(withoutSlicerPath).Length;
            long sizeWithSlicer = new FileInfo(withSlicerPath).Length;

            Console.WriteLine();
            Console.WriteLine("File size comparison:");
            Console.WriteLine($"- Without slicer: {sizeWithoutSlicer} bytes");
            Console.WriteLine($"- With slicer   : {sizeWithSlicer} bytes");

            if (sizeWithSlicer > sizeWithoutSlicer)
            {
                Console.WriteLine($"The workbook with slicer is larger by {sizeWithSlicer - sizeWithoutSlicer} bytes.");
            }
            else if (sizeWithSlicer < sizeWithoutSlicer)
            {
                Console.WriteLine($"Unexpected: the workbook with slicer is smaller by {sizeWithoutSlicer - sizeWithSlicer} bytes.");
            }
            else
            {
                Console.WriteLine("Both files have the same size.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}