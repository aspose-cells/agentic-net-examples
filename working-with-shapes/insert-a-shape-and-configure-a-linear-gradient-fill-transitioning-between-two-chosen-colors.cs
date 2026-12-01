// Title: Create a rectangle shape with a horizontal two‑color gradient fill (red to blue) in an Excel worksheet using Aspose.Cells for .NET (C#)
// Common Searches: aspnet cells add rectangle shape with horizontal gradient fill c# | how to apply a two‑color linear gradient to an Excel shape using Aspose.Cells | C# example for setting red to blue gradient on a shape in a workbook | Aspose.Cells SetTwoColorGradient method usage in .NET | create Excel shape with gradient fill programmatically in C#
// Tags: Aspose.Cells rectangle shape gradient fill | two‑color linear gradient fill .NET | horizontal gradient style Aspose.Cells | set shape fill type gradient C# | add shape to Excel worksheet Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The sample creates a new workbook, inserts a rectangle shape on the first worksheet, sets its fill type to Gradient, applies a horizontal two‑color gradient from Red to Blue via SetTwoColorGradient, and saves the workbook as GradientShapeDemo.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Add a rectangle shape to the worksheet
            // Parameters: drawing type, upper left row, upper left column, top offset, left offset, height, width
            Shape shape = sheet.Shapes.AddShape(
                MsoDrawingType.Rectangle, // shape type
                2,    // upper left row
                0,    // upper left column
                2,    // top offset (in points)
                0,    // left offset (in points)
                200,  // height (in points)
                300   // width (in points)
            );

            // Set the fill type to gradient
            shape.Fill.FillType = FillType.Gradient;

            // Configure a linear (horizontal) two‑color gradient from Red to Blue
            // GradientStyleType.Horizontal creates a left‑to‑right linear gradient
            shape.Fill.SetTwoColorGradient(
                Color.Red,          // start color
                Color.Blue,         // end color
                GradientStyleType.Horizontal,
                1                   // variant (1‑4, 1 is the default)
            );

            // Save the workbook to a file
            string outputFile = "GradientShapeDemo.xlsx";
            workbook.Save(outputFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputFile}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
