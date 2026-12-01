// Title: How to set the roundness adjustment of a Rounded Rectangle auto shape in Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set roundness of a rounded rectangle auto shape | modify shape geometry guide values in an Excel workbook using Aspose.Cells | change corner radius of rounded rectangle shape with Aspose.Cells .NET | add shape adjustment guide for rounded rectangle in Aspose.Cells | C# example for using ShapeAdjustValues to adjust shape roundness
// Tags: rounded rectangle roundness Aspose.Cells | shapeadjustvalues guide C# | auto shape geometry modification .NET | adjust shape corner radius Aspose.Cells | Excel shape adjustment example C#

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AdjustRoundedRectangleCallout
{
    // The sample creates a new workbook, adds a Rounded Rectangle auto shape, accesses its Geometry object, and sets the roundness adjustment value to 0.2 (adding the guide if missing). It prints the adjusted guide values and saves the workbook as RoundedRectangleCalloutAdjusted.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Add a Rounded Rectangle auto shape.
                // Parameters: AutoShapeType, upper left row, upper left column, upper left offset X, upper left offset Y, width, height
                // Row/Column indices are zero‑based.
                Shape shape = worksheet.Shapes.AddAutoShape(
                    AutoShapeType.RoundedRectangle, // valid shape type
                    5,    // row
                    2,    // column
                    0,    // offset X (pixels)
                    0,    // offset Y (pixels)
                    300,  // width (pixels)
                    150   // height (pixels)
                );

                // Access the geometry of the shape
                Geometry geometry = shape.Geometry;

                // The Rounded Rectangle shape has one adjustment value (roundness).
                // We'll set it explicitly. If the collection is empty we can add the guide by name.
                if (geometry.ShapeAdjustValues.Count == 0)
                {
                    geometry.ShapeAdjustValues.Add("Roundness", 0.2); // 20% roundness
                }
                else
                {
                    // Modify existing guide (index 0)
                    geometry.ShapeAdjustValues[0].Value = 0.2; // 20% roundness
                }

                // Optional: display the adjusted values in the console
                Console.WriteLine("Adjusted Shape Geometry Values:");
                for (int i = 0; i < geometry.ShapeAdjustValues.Count; i++)
                {
                    ShapeGuide guide = geometry.ShapeAdjustValues[i];
                    Console.WriteLine($"Guide {i}: Value = {guide.Value}");
                }

                // Save the workbook to a file
                string outputPath = "RoundedRectangleCalloutAdjusted.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
