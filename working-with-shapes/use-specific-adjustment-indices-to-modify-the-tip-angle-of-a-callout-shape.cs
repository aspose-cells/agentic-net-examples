// Title: Changing the tip angle of a Line Callout shape via adjustment index 0 with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set adjustment index 0 to change callout tip angle | how to modify line callout with border tip angle in an Excel file using Aspose.Cells | C# example for updating shape geometry adjustment values in Aspose.Cells workbook | add custom angle guide to callout shape when no adjustment values exist Aspose.Cells | adjust callout shape tip angle to 36 degrees programmatically with Aspose.Cells .NET
// Tags: Aspose.Cells callout shape tip angle | shape geometry adjustment index Aspose.Cells | modify line callout geometry C# | add shape adjustment guide Aspose.Cells | Excel workbook callout shape customization .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace CalloutTipAngleDemo
{
    // The sample creates a workbook, inserts a LineCalloutWithBorder2 auto shape, styles it, displays any existing geometry adjustment values, then sets the first adjustment guide (index 0) to 0.4 (≈36°) to change the tip angle or adds a new "Angle" guide if none exist, prints the updated values, and saves the file as CalloutTipAngleDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Add a callout shape (Line Callout with Border) to the worksheet
            // Parameters: AutoShapeType, topRow, top, leftColumn, left, height, width
            Shape callout = worksheet.Shapes.AddAutoShape(
                AutoShapeType.LineCalloutWithBorder2, // callout shape type
                2,    // top row index
                0,    // vertical offset (pixels) from the top of the row
                2,    // left column index
                0,    // horizontal offset (pixels) from the left of the column
                100,  // height in pixels
                200   // width in pixels
            );

            // Set some visual properties so the shape is easily visible
            callout.Fill.FillType = FillType.Solid;
            callout.Fill.SolidFill.Color = System.Drawing.Color.LightYellow;
            callout.Line.DashStyle = MsoLineDashStyle.Solid;
            callout.Line.Weight = 1.5;
            callout.Line.SolidFill.Color = System.Drawing.Color.DarkBlue;
            callout.Text = "Callout with modified tip angle";

            // Display the initial adjustment values (if any)
            Console.WriteLine("Initial adjustment values for the callout shape:");
            if (callout.Geometry.ShapeAdjustValues.Count > 0)
            {
                for (int i = 0; i < callout.Geometry.ShapeAdjustValues.Count; i++)
                {
                    Console.WriteLine($"  Index {i}: {callout.Geometry.ShapeAdjustValues[i].Value}");
                }
            }
            else
            {
                Console.WriteLine("  No adjustment values present.");
            }

            // ------------------------------------------------------------
            // Modify the tip angle of the callout shape.
            // For callout shapes, the first adjustment (index 0) controls the
            // tip angle (the angle between the callout line and the tip edge).
            // The value is a double where 0.0 = 0° and 1.0 = 90° (approx.).
            // ------------------------------------------------------------
            const double desiredTipAngle = 0.4; // roughly 36°
            if (callout.Geometry.ShapeAdjustValues.Count > 0)
            {
                // Update the first adjustment guide
                callout.Geometry.ShapeAdjustValues[0].Value = desiredTipAngle;
                Console.WriteLine($"\nModified tip angle (adjust index 0) to {desiredTipAngle}");
            }
            else
            {
                // If the collection is empty, add a new guide named "Angle"
                // The name is optional; the important part is the value.
                callout.Geometry.ShapeAdjustValues.Add("Angle", desiredTipAngle);
                Console.WriteLine($"\nAdded new adjustment guide 'Angle' with value {desiredTipAngle}");
            }

            // Show the adjusted values after modification
            Console.WriteLine("\nAdjustment values after modification:");
            for (int i = 0; i < callout.Geometry.ShapeAdjustValues.Count; i++)
            {
                Console.WriteLine($"  Index {i}: {callout.Geometry.ShapeAdjustValues[i].Value}");
            }

            // Save the workbook to a file
            string outputPath = "CalloutTipAngleDemo.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"\nWorkbook saved to '{outputPath}'.");
        }
    }
}
