// Title: Calculate the average X and Y coordinates of a shape’s connection points using Aspose.Cells for .NET (C#)
// Common Searches: C# how to get average position of shape connection points with Aspose.Cells | Aspose.Cells iterate GetConnectionPoints to compute centroid of a rectangle shape | sample code for averaging shape connection points in an Excel workbook using Aspose.Cells .NET | determine average X Y of shape connection points in a workbook with Aspose.Cells C# | calculate shape connection point centroid Aspose.Cells example
// Tags: calculate average connection points Aspose.Cells | shape GetConnectionPoints iteration C# | shape centroid computation Aspose.Cells .NET | Excel workbook shape geometry Aspose.Cells | C# Aspose.Cells shape connection points processing

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The example creates a new workbook, adds a rectangle shape, retrieves its connection points via GetConnectionPoints, filters out invalid entries, sums the X and Y values, computes the average coordinates, prints the result, and saves the workbook as an .xlsx file.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Add a rectangle shape to the worksheet.
            // Parameters: upper left row, upper left column, top offset (pixels), left offset (pixels), height (pixels), width (pixels)
            Shape shape = worksheet.Shapes.AddRectangle(2, 1, 0, 0, 100, 200);

            // Retrieve the connection points of the shape.
            // Each point is a float[2] where [0] = X and [1] = Y.
            float[][] connectionPoints = shape.GetConnectionPoints();

            if (connectionPoints == null || connectionPoints.Length == 0)
            {
                Console.WriteLine("The shape does not contain any connection points.");
                return;
            }

            // Calculate the average X and Y coordinates.
            double sumX = 0;
            double sumY = 0;
            int validCount = 0;

            foreach (float[] point in connectionPoints)
            {
                // Guard against malformed entries.
                if (point == null || point.Length < 2)
                    continue;

                sumX += point[0];
                sumY += point[1];
                validCount++;
            }

            if (validCount == 0)
            {
                Console.WriteLine("No valid connection points were found.");
                return;
            }

            double avgX = sumX / validCount;
            double avgY = sumY / validCount;

            Console.WriteLine($"Average Connection Point: X = {avgX}, Y = {avgY}");

            // Save the workbook (optional, just to verify the shape exists in the file).
            workbook.Save("ShapeConnectionPointsDemo.xlsx");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
