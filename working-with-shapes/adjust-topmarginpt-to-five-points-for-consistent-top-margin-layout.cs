// Title: Set a shape's text top margin to 5 points in an Excel worksheet using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set shape text top margin to 5 points | disable automatic margins for shape text in Excel using Aspose.Cells | C# example of ShapeTextAlignment TopMarginPt property | adjust rectangle shape text layout with manual margins Aspose.Cells | save workbook as Xlsx after modifying shape text margins in .NET
// Tags: ShapeTextAlignment TopMarginPt C# | manual shape text margin Aspose.Cells | rectangle shape text alignment Aspose.Cells | Excel shape margin configuration .NET | Aspose.Cells save workbook Xlsx

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Drawing.Texts;

// The example creates a workbook, adds a rectangle shape, sets its text, disables automatic margins, assigns a 5‑point top margin via ShapeTextAlignment.TopMarginPt, and saves the file as an Xlsx workbook.
class Program
{
    static void Main()
    {
        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet worksheet = workbook.Worksheets[0];

        // Add a rectangle shape to the worksheet
        // Parameters: upper left row, upper left column, upper left offset,
        //             lower right row, lower right column, lower right offset
        Shape shape = worksheet.Shapes.AddRectangle(2, 1, 0, 5, 4, 0);
        shape.Text = "Sample text with a consistent top margin";

        // Access the text alignment settings of the shape
        ShapeTextAlignment textAlignment = shape.TextBody.TextAlignment;

        // Set the top margin to exactly five points
        textAlignment.TopMarginPt = 5.0;

        // Ensure the manual margin is used (disable automatic margins)
        textAlignment.IsAutoMargin = false;

        // Save the workbook to a file
        string outputFile = "TopMarginDemo.xlsx";
        workbook.Save(outputFile, SaveFormat.Xlsx);

        Console.WriteLine($"Workbook saved as '{outputFile}'.");
        Console.WriteLine($"TopMarginPt is now set to {textAlignment.TopMarginPt} points.");
    }
}
