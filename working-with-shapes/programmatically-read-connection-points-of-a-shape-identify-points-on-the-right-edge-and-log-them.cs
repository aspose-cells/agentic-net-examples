// Title: Read shape connection points and log those on the right edge using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# get connection points of a rectangle shape | filter shape connection points that lie on the right side in Aspose.Cells | C# example to identify right‑edge connection points of a shape with Aspose.Cells | log shape connection coordinates to console using Aspose.Cells .NET | determine shape width and compare with connection point X coordinate Aspose.Cells
// Tags: Aspose.Cells GetConnectionPoints C# example | right edge shape connection point filtering | shape width comparison with connection point X Aspose.Cells | logging shape connection coordinates .NET | saving workbook after shape manipulation Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeConnectionPointsDemo
{
    // The sample creates a workbook, adds a rectangle shape, retrieves all its connection points via GetConnectionPoints(), calculates the shape's right‑edge X coordinate using the shape's Width, and writes to the console any points whose X value matches that edge within a tolerance. The workbook is then saved to an .xlsx file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook and add a shape (rectangle) to the first sheet
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Parameters: upper left row, upper left column, top offset (px), left offset (px), height (px), width (px)
                // Adding a rectangle shape at cell B2 (row 1, column 1) with size 150x80 pixels
                Shape shape = worksheet.Shapes.AddRectangle(1, 1, 0, 0, 150, 80);

                // Optional: give the shape a name for easier debugging
                shape.Name = "DemoRectangle";

                // -----------------------------------------------------------------
                // 2. Retrieve all connection points of the shape
                // -----------------------------------------------------------------
                float[][] connectionPoints = shape.GetConnectionPoints();

                if (connectionPoints == null || connectionPoints.Length == 0)
                {
                    Console.WriteLine("No connection points were found for the shape.");
                    return;
                }

                Console.WriteLine($"Total connection points retrieved: {connectionPoints.Length}");

                // -----------------------------------------------------------------
                // 3. Determine the X coordinate that represents the right edge.
                //    The GetConnectionPoints method returns coordinates relative to the
                //    shape's top‑left corner (0,0). Therefore the right edge X value equals
                //    the shape's width.
                // -----------------------------------------------------------------
                float shapeWidth = shape.Width; // Width in pixels
                const float tolerance = 0.5f;   // Allow a small tolerance for floating point rounding

                // -----------------------------------------------------------------
                // 4. Identify and log points that lie on the right edge
                // -----------------------------------------------------------------
                Console.WriteLine("Connection points located on the right edge:");
                bool anyRightEdge = false;

                for (int i = 0; i < connectionPoints.Length; i++)
                {
                    float x = connectionPoints[i][0];
                    float y = connectionPoints[i][1];

                    if (Math.Abs(x - shapeWidth) <= tolerance)
                    {
                        anyRightEdge = true;
                        Console.WriteLine($"  Point {i + 1}: X = {x}, Y = {y}");
                    }
                }

                if (!anyRightEdge)
                {
                    Console.WriteLine("  No connection points were found on the right edge.");
                }

                // -----------------------------------------------------------------
                // 5. Save the workbook (optional – demonstrates that the shape persists)
                // -----------------------------------------------------------------
                string outputPath = "ShapeConnectionPointsDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
