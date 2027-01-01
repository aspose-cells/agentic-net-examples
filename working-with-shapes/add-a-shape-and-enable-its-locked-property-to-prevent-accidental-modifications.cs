using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsShapeLockDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // Add a rectangle shape to the worksheet
                // Parameters: upper left row, top offset (pixels), upper left column, left offset (pixels), height (pixels), width (pixels)
                Shape rectangle = sheet.Shapes.AddRectangle(2, 0, 2, 0, 100, 200);
                rectangle.Name = "LockedRectangle";

                // Set visual properties (optional)
                rectangle.Fill.FillType = FillType.Solid;
                rectangle.Fill.SolidFill.Color = System.Drawing.Color.LightCoral;
                rectangle.Line.Weight = 2;
                // Correct way to set line color
                rectangle.Line.SolidFill.Color = System.Drawing.Color.DarkRed;

                // Protect the worksheet for objects (shapes). This enforces the locked setting.
                // Using ProtectionType.Objects ensures that locked objects cannot be edited.
                sheet.Protect(ProtectionType.Objects);

                // Save the workbook
                string outputPath = "LockedShapeDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The rectangle shape is locked. To edit it, you must unprotect the worksheet first.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}