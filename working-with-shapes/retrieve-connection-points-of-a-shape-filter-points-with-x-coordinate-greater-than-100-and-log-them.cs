// Title: How to retrieve and filter rectangle shape connection points with X > 100 using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# get shape connection points and filter by X coordinate | C# example to list rectangle shape connection points where X is greater than 100 | Retrieve connection points of a shape in Aspose.Cells and log points with X > 100 | How to use GetConnectionPoints method in Aspose.Cells to filter points | Aspose.Cells shape connection points filtering tutorial for .NET
// Tags: Aspose.Cells GetConnectionPoints method | C# filter shape connection points by X value | rectangle shape connection points extraction | log filtered shape points in .NET | Aspose.Cells shape connection point example

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeConnectionPointsDemo
{
    // The sample creates a workbook, adds a rectangle shape, retrieves its connection points via GetConnectionPoints(), prints the total count, logs each point whose X coordinate exceeds 100, and saves the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Add a rectangle shape to the worksheet.
                // Parameters: upper left row, upper left column, upper left row offset (pixels),
                // upper left column offset (pixels), height (pixels), width (pixels)
                Shape rectangle = worksheet.Shapes.AddRectangle(2, 2, 0, 0, 150, 200);

                // Retrieve all connection points of the shape.
                // Each point is a float[2] array where [0] = X, [1] = Y.
                float[][] connectionPoints = rectangle.GetConnectionPoints();

                if (connectionPoints == null || connectionPoints.Length == 0)
                {
                    Console.WriteLine("No connection points were returned for the shape.");
                }
                else
                {
                    Console.WriteLine($"Total connection points retrieved: {connectionPoints.Length}");
                    Console.WriteLine("Connection points with X > 100:");

                    bool anyMatch = false;
                    for (int i = 0; i < connectionPoints.Length; i++)
                    {
                        float x = connectionPoints[i][0];
                        float y = connectionPoints[i][1];

                        if (x > 100f)
                        {
                            anyMatch = true;
                            Console.WriteLine($"  Point {i + 1}: X = {x}, Y = {y}");
                        }
                    }

                    if (!anyMatch)
                    {
                        Console.WriteLine("  No connection points have an X coordinate greater than 100.");
                    }
                }

                // Optionally save the workbook to verify the shape exists.
                string outputPath = "ShapeConnectionPointsDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Log any unexpected errors.
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine($"Stack Trace: {ex.StackTrace}");
            }
        }
    }
}
