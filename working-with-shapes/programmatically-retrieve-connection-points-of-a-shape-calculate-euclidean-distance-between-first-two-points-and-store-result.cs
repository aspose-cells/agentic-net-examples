// Title: C# Aspose.Cells example: Retrieve shape connection points, compute Euclidean distance between the first two points, and store the result in an Excel worksheet
// Common Searches: how to use GetConnectionPoints to read shape points in Aspose.Cells C# | c# calculate distance between two shape connection points in an Excel workbook | save computed numeric value to a cell using Aspose.Cells .NET API | example of adding a rectangle shape and accessing its connection points with Aspose.Cells | Aspose.Cells C# code to measure Euclidean distance between shape anchors
// Tags: shape connection points API Aspose.Cells | compute Euclidean distance C# | write value to worksheet cell Aspose.Cells | add rectangle shape Aspose.Cells | access shape points C# | persist distance in Excel workbook Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeConnectionPointsDemo
{
    // The sample creates a new workbook, adds a rectangle shape, retrieves its connection points via GetConnectionPoints, extracts the first two points, calculates the Euclidean distance between them, writes the distance to cells A1 and B1, and saves the workbook as ShapeConnectionPointsResult.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Output file for the workbook
            const string outputFile = "ShapeConnectionPointsResult.xlsx";

            try
            {
                // 1. Create a new workbook and obtain the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Add a shape that provides connection points.
                //    AddRectangle(row, column, rowOffset, columnOffset, height, width)
                Shape shape = worksheet.Shapes.AddRectangle(2, 2, 0, 0, 100, 200);

                // 3. Retrieve all connection points of the shape.
                //    Each point is a float[2] where [0] = X and [1] = Y.
                float[][] connectionPoints = shape.GetConnectionPoints();

                // Validate that at least two points exist.
                if (connectionPoints == null || connectionPoints.Length < 2)
                {
                    Console.WriteLine("The shape does not contain at least two connection points.");
                    return;
                }

                // 4. Extract the first two points.
                float x1 = connectionPoints[0][0];
                float y1 = connectionPoints[0][1];
                float x2 = connectionPoints[1][0];
                float y2 = connectionPoints[1][1];

                // 5. Compute Euclidean distance between the two points.
                double distance = Math.Sqrt(Math.Pow(x2 - x1, 2) + Math.Pow(y2 - y1, 2));

                // 6. Output the results to the console.
                Console.WriteLine($"First connection point: ({x1}, {y1})");
                Console.WriteLine($"Second connection point: ({x2}, {y2})");
                Console.WriteLine($"Euclidean distance between first two points: {distance}");

                // 7. Store the distance in the worksheet for persistence.
                worksheet.Cells["A1"].PutValue("Distance between first two connection points:");
                worksheet.Cells["B1"].PutValue(distance);

                // 8. Save the workbook.
                workbook.Save(outputFile);
                Console.WriteLine($"Workbook saved to \"{outputFile}\"");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors.
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
