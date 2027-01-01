// Title: Add a rectangle AutoShape to an Excel worksheet and hide it with Aspose.Cells for .NET
// Common Searches: how to add a rectangle auto shape and hide it using Aspose.Cells in C# | Aspose.Cells hide shape from worksheet view C# | set IsHidden property for a shape in Aspose.Cells .NET | create hidden rectangle shape in an Excel workbook with Aspose.Cells | programmatically conceal an AutoShape in a workbook using Aspose.Cells
// Tags: add rectangle autoshape Aspose.Cells | set shape IsHidden property C# | hide autoshape in Excel workbook | Aspose.Cells shape visibility control | create hidden shape worksheet .NET | auto shape fill color Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The example creates a new Workbook, inserts a rectangle AutoShape on the first worksheet, assigns a name and solid light‑blue fill, sets the shape's IsHidden property to true to hide it from the worksheet view, and saves the file as ShapeHiddenDemo.xlsx.
class Program
{
    static void Main()
    {
        // Create a new workbook.
        Workbook workbook = new Workbook();

        // Get the first worksheet.
        Worksheet sheet = workbook.Worksheets[0];

        // Add a rectangle auto‑shape to the worksheet.
        // Signature: AddAutoShape(AutoShapeType type, int upperLeftRow, int upperLeftColumn,
        //                         double width, double height, int upperLeftRowOffset, int upperLeftColumnOffset)
        Shape shape = sheet.Shapes.AddAutoShape(
            AutoShapeType.Rectangle, // shape type
            2,                       // upper‑left row (zero‑based)
            0,                       // upper‑left column (zero‑based)
            120,                     // width (points)
            60,                      // height (points)
            0,                       // row offset
            0);                      // column offset

        // Optional: give the shape a name and a fill colour.
        shape.Name = "HiddenRectangle";
        shape.Fill.FillType = FillType.Solid;
        shape.Fill.SolidFill.Color = System.Drawing.Color.LightBlue;

        // Hide the shape from the worksheet view.
        shape.IsHidden = true;

        // Save the workbook.
        const string outputPath = "ShapeHiddenDemo.xlsx";
        workbook.Save(outputPath);

        Console.WriteLine($"Workbook saved to \"{outputPath}\". The shape is hidden.");
    }
}
