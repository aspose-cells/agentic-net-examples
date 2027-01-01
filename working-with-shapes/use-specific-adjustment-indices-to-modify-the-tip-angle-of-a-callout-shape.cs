// Title: Adjust the tip angle of a LineCalloutWithBorder2 shape via ShapeAdjustValues index in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# change callout shape tip angle by adjust index | How to modify ShapeAdjustValues for a line callout in .NET | Set custom angle for LineCalloutWithBorder2 using Aspose.Cells geometry | Programmatically update callout guide value in generated Excel workbook with Aspose.Cells | C# example for adjusting callout tip angle in an Excel file
// Tags: adjust callout tip angle Aspose.Cells | ShapeAdjustValues index modification C# | LineCalloutWithBorder2 geometry adjustment | custom shape guide value Excel Aspose | Aspose.Cells shape geometry editing

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace CalloutAdjustDemo
{
    // The sample creates a workbook, adds a LineCalloutWithBorder2 auto shape, accesses its Geometry, reads existing ShapeAdjustValues, sets the third adjust value (index 2) to 45 degrees to change the callout tip angle (or adds a new guide if needed), and saves the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the resulting workbook will be saved
            const string outputPath = "CalloutAdjustDemo.xlsx";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Add a callout shape (Line Callout with Border) to the worksheet
                // Parameters: AutoShapeType, topRow, top (pixel offset), leftColumn, left (pixel offset), height, width
                Shape callout = worksheet.Shapes.AddAutoShape(
                    AutoShapeType.LineCalloutWithBorder2, // Callout shape type
                    2,    // topRow index (zero‑based)
                    0,    // top pixel offset within the row
                    2,    // leftColumn index (zero‑based)
                    0,    // left pixel offset within the column
                    100,  // height in pixels
                    200   // width in pixels
                );

                // Give the shape a visible fill and line so we can see the result
                callout.Fill.SolidFill.Color = System.Drawing.Color.LightYellow;
                callout.Line.Weight = 1.5;
                callout.Line.DashStyle = MsoLineDashStyle.Solid;
                callout.Line.SolidFill.Color = System.Drawing.Color.DarkBlue;

                // Access the geometry of the shape
                Geometry geometry = callout.Geometry;

                // Display the current adjust values (if any)
                Console.WriteLine("Initial adjust values:");
                for (int i = 0; i < geometry.ShapeAdjustValues.Count; i++)
                {
                    Console.WriteLine($"  Index {i}: {geometry.ShapeAdjustValues[i].Value}");
                }

                // The tip angle of a callout shape is typically the third adjust value (index 2).
                // Verify that the collection has at least three entries.
                const int tipAngleIndex = 2;
                double newAngle = 45.0; // Desired tip angle in degrees

                if (geometry.ShapeAdjustValues.Count > tipAngleIndex)
                {
                    // Directly modify the existing adjust value at the specified index
                    geometry.ShapeAdjustValues[tipAngleIndex].Value = newAngle;
                    Console.WriteLine($"\nTip angle (index {tipAngleIndex}) set to {newAngle} degrees using index.");
                }
                else
                {
                    // If the collection is shorter, add a new adjust value with a name that Excel recognises.
                    // This fallback ensures the program works even if the shape's default guide count changes.
                    geometry.ShapeAdjustValues.Add("Angle", newAngle);
                    Console.WriteLine($"\nTip angle added as a new guide with value {newAngle} degrees.");
                }

                // Show the adjusted values after modification
                Console.WriteLine("\nAdjusted values after change:");
                for (int i = 0; i < geometry.ShapeAdjustValues.Count; i++)
                {
                    Console.WriteLine($"  Index {i}: {geometry.ShapeAdjustValues[i].Value}");
                }

                // Save the workbook
                workbook.Save(outputPath);
                Console.WriteLine($"\nWorkbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors; do not hide failures
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
