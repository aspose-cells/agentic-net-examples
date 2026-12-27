using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace CameraShapeRefreshDemo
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
                sheet.Name = "DataSheet";

                // -----------------------------------------------------------------
                // 2. Populate a source range that will be displayed by the camera
                // -----------------------------------------------------------------
                sheet.Cells["A1"].PutValue("Item");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["A3"].PutValue("Orange");
                sheet.Cells["B3"].PutValue(15);

                // -----------------------------------------------------------------
                // 3. Add a linked picture (camera) that points to the range A1:B3
                //    Use AddLinkedPicture overload to create a camera shape.
                // -----------------------------------------------------------------
                ShapeCollection shapes = sheet.Shapes;

                // Parameters: upper left row, upper left column, height (in rows), width (in columns), source range
                // Use positional arguments to avoid mismatched named parameters.
                Picture camera = shapes.AddLinkedPicture(
                    5,   // upper left row
                    0,   // upper left column
                    10,  // height in rows
                    5,   // width in columns
                    "A1:B3" // source range
                );

                // Optional: give the camera a name for later reference
                camera.Name = "DataCamera";

                // -----------------------------------------------------------------
                // 4. Change the source data after the camera has been created
                // -----------------------------------------------------------------
                sheet.Cells["A2"].PutValue("Banana");
                sheet.Cells["B2"].PutValue(20);

                // -----------------------------------------------------------------
                // 5. Refresh all linked shapes (including the camera) so that they reflect the updated range
                // -----------------------------------------------------------------
                workbook.RefreshAll();

                // -----------------------------------------------------------------
                // 6. Save the workbook to verify the camera picture contains the latest data.
                // -----------------------------------------------------------------
                string outputPath = Path.Combine(Environment.CurrentDirectory, "CameraRefreshDemo.xlsx");
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
                Console.WriteLine("The camera shape has been refreshed to show the latest range content.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}