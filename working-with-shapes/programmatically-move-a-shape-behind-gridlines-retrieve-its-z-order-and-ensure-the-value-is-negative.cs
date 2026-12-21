// Title: Programmatically place a rectangle shape behind worksheet gridlines and verify negative Z‑order with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# move shape behind worksheet gridlines | retrieve negative ZOrderPosition of a shape using Aspose.Cells | C# example of ToFrontOrBack method with negative offset in Excel file | how to confirm a shape is behind gridlines after moving in Aspose.Cells | adjust shape Z‑order programmatically in Aspose.Cells workbook
// Tags: send shape to back of worksheet Aspose.Cells | access shape ZOrderPosition property Aspose.Cells | ToFrontOrBack method with negative value Aspose.Cells | create rectangle shape on worksheet Aspose.Cells | programmatic Z-order correction Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The sample creates a new workbook, adds a rectangle shape, sends it behind the worksheet gridlines using ToFrontOrBack(-100), reads its ZOrderPosition, ensures the Z-order is negative (adjusting if needed), and saves the file.
class Program
{
    static void Main()
    {
        // Path to the output workbook
        const string outputPath = "ShapeBehindGridlines.xlsx";

        try
        {
            // 1. Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // 2. Add a rectangle shape
            // Parameters: upper left row, upper left column, top offset, left offset, height, width
            Shape shape = worksheet.Shapes.AddRectangle(2, 0, 2, 0, 150, 150);
            shape.Name = "DemoRectangle";
            shape.AlternativeText = "Rectangle placed behind gridlines";

            // Optional: give the shape a visible fill so we can see it after saving
            shape.Fill.FillType = FillType.Solid;
            shape.Fill.SolidFill.Color = System.Drawing.Color.LightCoral;

            // 3. Move the shape behind the gridlines.
            // Negative value sends the shape to the back.
            shape.ToFrontOrBack(-100);

            // 4. Retrieve the Z‑order of the shape.
            // In Aspose.Cells the property is ZOrderPosition.
            int zOrder = shape.ZOrderPosition;

            // 5. Verify that the Z‑order is negative.
            if (zOrder < 0)
            {
                Console.WriteLine($"Success: Shape \"{shape.Name}\" is behind gridlines. Z‑order = {zOrder}");
            }
            else
            {
                Console.WriteLine($"Warning: Expected a negative Z‑order but got {zOrder}. Adjusting...");
                // Defensive loop to ensure the shape is sent further back.
                while (zOrder >= 0)
                {
                    shape.ToFrontOrBack(-1);
                    zOrder = shape.ZOrderPosition;
                }
                Console.WriteLine($"Adjusted Z‑order = {zOrder}");
            }

            // 6. Save the workbook so the result can be inspected.
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to \"{outputPath}\"");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
