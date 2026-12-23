// Title: C# example: place a rectangle shape directly above an ellipse in an Excel worksheet using Aspose.Cells
// Common Searches: Aspose.Cells C# move rectangle shape above ellipse in worksheet | How to change Z-order of Excel shapes with Aspose.Cells .NET | C# code to set shape stacking order in an XLSX file using Aspose.Cells | Using Shape.ToFrontOrBack to position shapes in Aspose.Cells | Adjust shape order so one shape is just above another in Aspose.Cells workbook
// Tags: Aspose.Cells shape Z-order adjustment | C# Excel shape layering with Aspose.Cells | Shape.ToFrontOrBack method Aspose.Cells | worksheet shapes ordering in XLSX | move rectangle above ellipse Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The sample creates a workbook, adds a rectangle and an ellipse, calculates their Z‑order indices, and uses Shape.ToFrontOrBack to move the rectangle so it sits directly above the ellipse before saving the file as XLSX.
class Program
{
    static void Main()
    {
        const string outputPath = "ZOrderAdjusted.xlsx";

        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Add a rectangle shape (shapeA)
            Shape shapeA = worksheet.Shapes.AddShape(
                MsoDrawingType.Rectangle, // rectangle type
                2,   // upper left row
                0,   // upper left column
                2,   // top offset (pixels)
                0,   // left offset (pixels)
                120, // height (pixels)
                120  // width (pixels)
            );
            shapeA.Name = "RectangleA";
            shapeA.Fill.FillType = FillType.Solid;
            shapeA.Fill.SolidFill.Color = Color.LightGreen;

            // Add an oval shape (shapeB) – use Oval instead of non‑existent Ellipse
            Shape shapeB = worksheet.Shapes.AddShape(
                MsoDrawingType.Oval, // oval (ellipse) type
                5,   // upper left row
                0,   // upper left column
                5,   // top offset
                0,   // left offset
                120, // height
                120  // width
            );
            shapeB.Name = "EllipseB";
            shapeB.Fill.FillType = FillType.Solid;
            shapeB.Fill.SolidFill.Color = Color.LightCoral;

            // Display initial Z‑order indices
            int indexA = worksheet.Shapes.IndexOf(shapeA);
            int indexB = worksheet.Shapes.IndexOf(shapeB);
            Console.WriteLine($"Initial Z‑order: RectangleA index = {indexA}, EllipseB index = {indexB}");

            // Determine how many positions to move shapeA so it sits just above shapeB
            int orders = 0;
            if (indexA < indexB)
            {
                // shapeA is behind shapeB; move it forward past shapeB
                orders = (indexB - indexA) + 1;
            }
            else if (indexA > indexB + 1)
            {
                // shapeA is too far in front; move it backward
                orders = -(indexA - (indexB + 1));
            }

            // Apply Z‑order adjustment if needed
            if (orders != 0)
            {
                shapeA.ToFrontOrBack(orders);
                Console.WriteLine($"Moved RectangleA by {orders} position(s) in Z‑order.");
            }
            else
            {
                Console.WriteLine("RectangleA is already just above EllipseB. No movement required.");
            }

            // Verify new indices
            int newIndexA = worksheet.Shapes.IndexOf(shapeA);
            int newIndexB = worksheet.Shapes.IndexOf(shapeB);
            Console.WriteLine($"After adjustment: RectangleA index = {newIndexA}, EllipseB index = {newIndexB}");

            // Save the workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
