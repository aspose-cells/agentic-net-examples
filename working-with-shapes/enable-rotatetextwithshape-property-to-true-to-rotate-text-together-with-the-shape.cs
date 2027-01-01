// Title: Rotate text together with a shape in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells rotate shape text together | Enable RotateTextWithShape property in Aspose.Cells example | How to make text rotate with a rectangle shape in Excel using Aspose.Cells | Aspose.Cells set shape rotation angle and rotate text C#
// Tags: Aspose.Cells RotateTextWithShape API | shape text rotation Aspose.Cells C# | Excel rectangle shape rotation Aspose.Cells | text body alignment settings Aspose.Cells | rotate shape with text Aspose.Cells .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Drawing.Texts;

namespace RotateTextWithShapeDemo
{
    // The sample creates a new workbook, adds a rectangle shape with text, sets the RotateTextWithShape property to true so the text rotates with the shape, applies a 45° rotation to the shape, configures wrapping and overflow options, and saves the file as an .xlsx workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Add a rectangle shape (you can also use AddTextBox, AddShape, etc.)
                // Parameters: upper left row, upper left column, upper left row offset, upper left column offset,
                // width (pixels), height (pixels)
                Shape shape = sheet.Shapes.AddRectangle(2, 1, 0, 0, 150, 80);
                shape.Text = "Rotated Text";

                // Access the text alignment object of the shape
                ShapeTextAlignment textAlignment = shape.TextBody.TextAlignment;

                // Enable rotating the text together with the shape
                textAlignment.RotateTextWithShape = true;

                // Rotate the shape itself to see the effect (e.g., 45 degrees)
                shape.RotationAngle = 45;

                // Optional: adjust other text alignment properties for better appearance
                textAlignment.IsTextWrapped = true;
                textAlignment.TextVerticalType = TextVerticalType.Horizontal;
                textAlignment.TextHorizontalOverflow = TextOverflowType.Clip;
                textAlignment.TextVerticalOverflow = TextOverflowType.Clip;

                // Save the workbook
                string outputPath = "RotateTextWithShapeDemo.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The rectangle shape is rotated 45°, and its text rotates together with the shape.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
