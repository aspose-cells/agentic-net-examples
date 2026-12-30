using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AdjustRoundedRectangleCallout
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output workbook
            const string outputPath = "RoundedRectangleCalloutAdjusted.xlsx";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Add a RoundedRectangle auto shape (used as a representative callout shape)
                Shape calloutShape = worksheet.Shapes.AddAutoShape(
                    AutoShapeType.RoundedRectangle, // valid enum value
                    2,          // top row
                    2,          // top offset (pixels)
                    0,          // left column
                    0,          // left offset (pixels)
                    300,        // height (pixels)
                    150);       // width (pixels)

                // Access the geometry of the shape
                Geometry geometry = calloutShape.Geometry;

                // Adjust the shape guides (Adj1 = distance of tip, Adj2 = angle)
                if (geometry.ShapeAdjustValues.Count == 0)
                {
                    geometry.ShapeAdjustValues.Add("Adj1", 0.2); // 20% of height
                    geometry.ShapeAdjustValues.Add("Adj2", 0.5); // 50% of width
                }
                else
                {
                    geometry.ShapeAdjustValues[0].Value = 0.2; // set Adj1
                    if (geometry.ShapeAdjustValues.Count > 1)
                    {
                        geometry.ShapeAdjustValues[1].Value = 0.5; // set Adj2
                    }
                }

                // Display the final adjustment values to the console
                Console.WriteLine("Adjusted Shape Geometry Values:");
                for (int i = 0; i < geometry.ShapeAdjustValues.Count; i++)
                {
                    ShapeGuide guide = geometry.ShapeAdjustValues[i];
                    Console.WriteLine($"  Guide {i}: Value = {guide.Value}");
                }

                // Save the workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}