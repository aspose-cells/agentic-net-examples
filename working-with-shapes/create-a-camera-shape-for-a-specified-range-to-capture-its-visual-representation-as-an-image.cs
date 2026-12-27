using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace CameraShapeDemo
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
                // 2. Populate some sample data that will be captured by the camera
                // -----------------------------------------------------------------
                Cells cells = sheet.Cells;
                for (int row = 0; row < 10; row++)
                {
                    for (int col = 0; col < 5; col++)
                    {
                        cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                    }
                }

                // Define the range that the camera will capture (e.g., B2:D6)
                string captureRange = "B2:D6";

                // -----------------------------------------------------------------
                // 3. Add a shape that simulates a camera capturing the defined range
                // -----------------------------------------------------------------
                // Parameters: upperLeftRow, top offset (pixels), upperLeftColumn, left offset (pixels), height, width
                int upperLeftRow = 12;   // place the shape a few rows below the data
                int upperLeftColumn = 0;
                int height = 200;        // height in pixels
                int width = 300;         // width in pixels

                // Aspose.Cells does not expose a CameraShape class in older versions.
                // As an alternative, we add a rectangle shape to represent the camera area.
                Shape cameraShape = sheet.Shapes.AddRectangle(
                    upperLeftRow,          // top row index
                    0,                     // top offset (pixels)
                    upperLeftColumn,       // left column index
                    0,                     // left offset (pixels)
                    height,
                    width);

                // Optional: customize the shape
                cameraShape.Name = "DemoCamera";
                cameraShape.IsLocked = false;
                cameraShape.Placement = PlacementType.FreeFloating;

                // -----------------------------------------------------------------
                // 4. Save the workbook (the shape will be visible in Excel)
                // -----------------------------------------------------------------
                string excelPath = Path.Combine(Environment.CurrentDirectory, "CameraShapeDemo.xlsx");
                workbook.Save(excelPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to: {excelPath}");

                // -----------------------------------------------------------------
                // 5. Render the worksheet (including the shape) to an image
                // -----------------------------------------------------------------
                string imagePath = Path.Combine(Environment.CurrentDirectory, "CameraShapeDemo.png");
                workbook.Save(imagePath, SaveFormat.Png);
                Console.WriteLine($"Worksheet rendered to image: {imagePath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}