using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Drawing.Texts;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Add a rectangle shape to the worksheet
            Shape shape = worksheet.Shapes.AddRectangle(1, 0, 1, 0, 150, 80);
            shape.Text = "Object initializer demo";

            // Access the existing ShapeTextAlignment object (read‑only property)
            ShapeTextAlignment alignment = shape.TextBody.TextAlignment;

            // Set multiple properties using object initializer style on the retrieved instance
            // (cannot assign a new instance because the property is read‑only)
            alignment.AutoSize = false;
            alignment.IsAutoMargin = true;
            alignment.TopMarginPt = 5.0;
            alignment.BottomMarginPt = 5.0;
            alignment.LeftMarginPt = 5.0;
            alignment.RightMarginPt = 5.0;
            alignment.IsTextWrapped = true;
            alignment.RotateTextWithShape = true;
            alignment.RotationAngle = 30;
            alignment.TextVerticalType = TextVerticalType.Horizontal;
            alignment.TextShapeType = AutoShapeType.TextBox;

            // Save the workbook to verify the changes
            string outputPath = "ShapeTextAlignmentObjectInitializer.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}