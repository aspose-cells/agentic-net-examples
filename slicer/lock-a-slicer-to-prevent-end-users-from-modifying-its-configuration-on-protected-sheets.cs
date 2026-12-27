using System;
using Aspose.Cells;
using Aspose.Cells.Tables;
using Aspose.Cells.Slicers;
using Aspose.Cells.Drawing;

namespace LockSlicerDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Populate sample data for the table
                // -----------------------------------------------------------------
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Amount");
                sheet.Cells["A2"].PutValue("Fruit");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["A3"].PutValue("Vegetable");
                sheet.Cells["B3"].PutValue(80);
                sheet.Cells["A4"].PutValue("Dairy");
                sheet.Cells["B4"].PutValue(150);

                // -----------------------------------------------------------------
                // 3. Convert the range into a ListObject (table)
                // -----------------------------------------------------------------
                // Range A1:B4 (0‑based indices) creates the table.
                int tableIndex = sheet.ListObjects.Add(0, 0, 4, 2, true);
                ListObject table = sheet.ListObjects[tableIndex];
                // Set a display name for the table (Name property is not available)
                table.DisplayName = "SalesData";
                table.ShowHeaderRow = true;
                table.ShowTableStyleFirstColumn = false;
                table.ShowTableStyleLastColumn = false;
                table.TableStyleType = TableStyleType.TableStyleMedium9;

                // -----------------------------------------------------------------
                // 4. Add a slicer for the "Category" column of the table
                // -----------------------------------------------------------------
                int slicerIndex = sheet.Slicers.Add(table, 0, "Category");
                Slicer slicer = sheet.Slicers[slicerIndex];

                // Position and size the slicer via its underlying shape
                SlicerShape slicerShape = slicer.Shape;
                slicerShape.Top = 200;          // points
                slicerShape.Left = 300;         // points
                slicerShape.WidthPt = 150;      // points
                slicerShape.HeightPt = 200;     // points

                // -----------------------------------------------------------------
                // 5. Protect the worksheet, allowing only object protection.
                //    This prevents users from moving or resizing the slicer.
                // -----------------------------------------------------------------
                sheet.Protect(ProtectionType.Objects);

                // -----------------------------------------------------------------
                // 6. Save the workbook
                // -----------------------------------------------------------------
                string outFile = "LockedSlicerDemo.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outFile}'.");
                Console.WriteLine("The slicer is locked and the worksheet is protected.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}