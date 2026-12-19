// Title: Set slicer width to 150 pixels and verify its size in an Excel workbook with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set slicer width in pixels example | How to read back slicer WidthPixel value using Aspose.Cells | Verify slicer dimensions after setting WidthPixel in .NET | Adjust slicer size programmatically in an Excel file with Aspose.Cells | C# code to create a pivot table slicer and set its width to 150 pixels
// Tags: slicer WidthPixel property Aspose.Cells C# | set slicer dimensions programmatically Excel | pivot table slicer customization Aspose.Cells | verify slicer size after setting property | Aspose.Cells workbook slicer appearance

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Slicers;

namespace SlicerWidthDemo
{
    // The example creates a workbook, adds sample data and a pivot table, inserts a slicer linked to the 'Category' field, sets the slicer's WidthPixel to 150 (and HeightPixel to 120), reads back the WidthPixel to confirm the value, outputs verification messages, and saves the file as SlicerWidthDemo.xlsx for visual inspection.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Populate sample data that will be used for a pivot table.
                // -----------------------------------------------------------------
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

                // -----------------------------------------------------------------
                // 3. Add a pivot table based on the data range.
                // -----------------------------------------------------------------
                // Data range: A1:C4
                // Destination: E1
                int pivotIndex = sheet.PivotTables.Add("A1:C4", "E1", "SalesPivot");
                PivotTable pivot = sheet.PivotTables[pivotIndex];

                // Row field: Category
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                // Column field: Product
                pivot.AddFieldToArea(PivotFieldType.Column, "Product");
                // Data field: Quantity (sum)
                pivot.AddFieldToArea(PivotFieldType.Data, "Quantity");

                // Refresh and calculate the pivot table.
                pivot.RefreshData();
                pivot.CalculateData();

                // -----------------------------------------------------------------
                // 4. Add a slicer linked to the pivot table for the "Category" field.
                // -----------------------------------------------------------------
                // The slicer will be placed at cell G1 (top‑left corner).
                int slicerIndex = sheet.Slicers.Add(pivot, "Category", "G1");
                Slicer slicer = sheet.Slicers[slicerIndex];

                // -----------------------------------------------------------------
                // 5. Set the slicer width to 150 pixels.
                // -----------------------------------------------------------------
                // Aspose.Cells provides both point‑based (Width) and pixel‑based
                // (WidthPixel) properties. The task explicitly asks for pixels.
                slicer.WidthPixel = 150;

                // Optional: also set a reasonable height so the slicer is visible.
                slicer.HeightPixel = 120;

                // -----------------------------------------------------------------
                // 6. Verify that the width was applied.
                // -----------------------------------------------------------------
                Console.WriteLine("Slicer Width (pixels) set to: " + slicer.WidthPixel);
                // Read back the property to ensure it matches the expected value.
                if (slicer.WidthPixel == 150)
                {
                    Console.WriteLine("Verification passed: Slicer width is correctly set to 150 pixels.");
                }
                else
                {
                    Console.WriteLine("Verification failed: Expected width 150 pixels, but got " + slicer.WidthPixel);
                }

                // -----------------------------------------------------------------
                // 7. Save the workbook so the slicer can be inspected manually if needed.
                // -----------------------------------------------------------------
                string outputPath = "SlicerWidthDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'. Open the file in Excel to visually confirm the slicer size.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
