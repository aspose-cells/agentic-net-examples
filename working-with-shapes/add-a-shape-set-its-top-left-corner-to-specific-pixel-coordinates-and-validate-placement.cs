// Title: Create a rectangle shape at exact pixel coordinates and verify its placement in an Excel workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# add rectangle shape with pixel offset to specific cell | How to set shape top and left offsets in pixels with Aspose.Cells .NET | Validate shape placement type MoveAndSize after adding shape in Aspose.Cells | Specify shape height and width in pixels when adding shape to worksheet using Aspose.Cells | Save workbook after positioning shape at row 2 column 2 with pixel offsets in Aspose.Cells
// Tags: rectangle shape pixel positioning Aspose.Cells | shape placement MoveAndSize Aspose.Cells | shape dimension pixels Aspose.Cells | worksheet shape collection add rectangle Aspose.Cells | validate shape coordinates Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapePlacementDemo
{
    // The example creates a new workbook, accesses the first worksheet, adds a rectangle shape at row 2 column 2 with top offset 15 px, left offset 30 px, height 120 px and width 250 px, sets its placement to MoveAndSize, validates the placement and size properties, and saves the workbook as ShapePlacementDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Get the ShapeCollection from the worksheet
                ShapeCollection shapes = worksheet.Shapes;

                // Define the desired pixel coordinates and size
                int upperLeftRow = 2;          // Row index (0‑based)
                int upperLeftColumn = 2;       // Column index (0‑based)
                int topOffsetPixels = 15;      // Vertical offset from the upper left row, in pixels
                int leftOffsetPixels = 30;     // Horizontal offset from the upper left column, in pixels
                int shapeHeightPixels = 120;   // Height of the shape, in pixels
                int shapeWidthPixels = 250;    // Width of the shape, in pixels

                // Add a rectangle shape with the specified parameters
                // Signature: AddRectangle(int upperLeftRow, int top, int upperLeftColumn, int left, int height, int width)
                Shape rectangle = shapes.AddRectangle(
                    upperLeftRow,
                    topOffsetPixels,
                    upperLeftColumn,
                    leftOffsetPixels,
                    shapeHeightPixels,
                    shapeWidthPixels);

                // Set the placement type so the shape moves and resizes with cells
                rectangle.Placement = PlacementType.MoveAndSize;

                // Validation section
                bool placementValid = rectangle.Placement == PlacementType.MoveAndSize;
                bool topValid = rectangle.Top == topOffsetPixels;
                bool leftValid = rectangle.Left == leftOffsetPixels;
                bool heightValid = rectangle.Height == shapeHeightPixels;
                bool widthValid = rectangle.Width == shapeWidthPixels;

                Console.WriteLine("=== Shape Placement Validation ===");
                Console.WriteLine($"Placement set to MoveAndSize: {(placementValid ? "PASS" : "FAIL")}");
                Console.WriteLine($"Top offset (expected {topOffsetPixels}, actual {rectangle.Top}): {(topValid ? "PASS" : "FAIL")}");
                Console.WriteLine($"Left offset (expected {leftOffsetPixels}, actual {rectangle.Left}): {(leftValid ? "PASS" : "FAIL")}");
                Console.WriteLine($"Height (expected {shapeHeightPixels}, actual {rectangle.Height}): {(heightValid ? "PASS" : "FAIL")}");
                Console.WriteLine($"Width  (expected {shapeWidthPixels}, actual {rectangle.Width}): {(widthValid ? "PASS" : "FAIL")}");

                // Save the workbook to the current directory
                string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "ShapePlacementDemo.xlsx");
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
