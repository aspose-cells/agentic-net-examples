// Title: How to decrease a shape's Z‑order by three positions and verify the new order using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# reduce shape ZOrderPosition by a specific number | move a shape backward three layers in an Excel worksheet with Aspose.Cells | verify shape stacking order after modifying ZOrderPosition in Aspose.Cells for .NET | prevent negative Z‑order values when adjusting shape order in Aspose.Cells | example of programmatically adjusting and checking shape Z‑order in .NET
// Tags: adjust shape ZOrderPosition Aspose.Cells | decrease shape stacking order C# | clamp shape Z-order to non‑negative Aspose.Cells | retrieve shape ZOrderPosition Aspose.Cells | save workbook after shape order change .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The example creates a workbook, adds three overlapping rectangle shapes, displays their initial Z‑order positions, subtracts three from the second shape's ZOrderPosition (ensuring it does not go below zero), sets the new value, verifies the updated order, and saves the workbook as ShapeZOrderAdjusted.xlsx.
class Program
{
    static void Main()
    {
        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet worksheet = workbook.Worksheets[0];

        // Add three overlapping shapes so we have a meaningful Z‑order
        Shape shape1 = worksheet.Shapes.AddRectangle(5, 5, 100, 100, 0, 0);
        Shape shape2 = worksheet.Shapes.AddRectangle(30, 30, 100, 100, 0, 0);
        Shape shape3 = worksheet.Shapes.AddRectangle(60, 60, 100, 100, 0, 0);

        // Show the initial Z‑order positions
        Console.WriteLine("Initial Z‑order positions:");
        PrintZOrder(shape1, "Shape1");
        PrintZOrder(shape2, "Shape2");
        PrintZOrder(shape3, "Shape3");

        // Adjust the Z‑order of shape2 by subtracting three from its current value
        try
        {
            int currentZ = shape2.ZOrderPosition;
            Console.WriteLine($"\nCurrent Z‑order of Shape2: {currentZ}");

            // Subtract three, but never go below zero (the frontmost position)
            int newZ = currentZ - 3;
            if (newZ < 0) newZ = 0;

            shape2.ZOrderPosition = newZ;
            Console.WriteLine($"New Z‑order of Shape2 set to: {newZ}");

            // Verify the change
            Console.WriteLine($"Verified Z‑order of Shape2: {shape2.ZOrderPosition}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error while adjusting Z‑order: {ex.Message}");
        }

        // Save the workbook so the result can be inspected manually
        string outputPath = "ShapeZOrderAdjusted.xlsx";
        workbook.Save(outputPath);
        Console.WriteLine($"\nWorkbook saved to \"{outputPath}\"");
    }

    static void PrintZOrder(Shape shape, string label)
    {
        Console.WriteLine($"{label}: {shape.ZOrderPosition}");
    }
}
