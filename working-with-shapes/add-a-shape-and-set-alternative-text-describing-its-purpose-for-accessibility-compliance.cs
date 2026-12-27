using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet worksheet = workbook.Worksheets[0];

        // Add a rectangle shape to the worksheet
        // Parameters: upperLeftRow, top (pixel offset), upperLeftColumn, left (pixel offset), height (pixels), width (pixels)
        Shape rectangle = worksheet.Shapes.AddRectangle(2, 10, 2, 10, 100, 200);
        rectangle.Name = "SalesRegionHighlight";

        // Set alternative (accessibility) text describing the shape's purpose
        rectangle.AlternativeText = "Rectangle highlighting the sales region in the report for accessibility compliance.";

        // Optional visual formatting
        rectangle.Fill.SolidFill.Color = System.Drawing.Color.LightBlue;
        rectangle.Line.Weight = 1.5;
        rectangle.Line.DashStyle = MsoLineDashStyle.Solid;

        // Save the workbook
        const string outputFile = "ShapeWithAlternativeText.xlsx";
        workbook.Save(outputFile, SaveFormat.Xlsx);
        Console.WriteLine($"Workbook saved successfully to '{outputFile}'.");
    }
}