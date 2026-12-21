// Title: Rotate rectangle shape text 45 degrees in an Excel file with Aspose.Cells for .NET (C#)
// Common Searches: asp.net rotate shape text 45 degrees using Aspose.Cells | c# set shape rotation angle Aspose.Cells example | how to rotate text inside a rectangle shape in Excel with Aspose.Cells | Aspose.Cells rotate shape and its text programmatically | sample code for rotating shape text in a workbook using C#
// Tags: shape rotation angle Aspose.Cells C# | rotate rectangle shape text Aspose.Cells | Aspose.Cells text formatting inside shapes | C# Excel shape manipulation Aspose.Cells | 45-degree shape text rotation example

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace RotateShapeTextDemo
{
    // This C# example creates a new workbook, adds a rectangle shape to the first worksheet, sets its text, rotates the shape (and the contained text) by 45 degrees using the Shape.RotationAngle property, applies bold, size, and blue color via TextOptions, and saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Add a rectangle shape to the worksheet
                // Parameters: upper left row, upper left column, upper left offset in pixels,
                //             upper left offset in pixels, height in pixels, width in pixels
                Shape shape = sheet.Shapes.AddShape(MsoDrawingType.Rectangle, 2, 1, 0, 0, 100, 200);

                // Set the text that will appear inside the shape
                shape.Text = "Rotated 45°";

                // Rotate the shape (including its text) by 45 degrees
                shape.RotationAngle = 45;

                // Adjust other text formatting for better visibility
                shape.TextOptions.IsBold = true;          // Bold text
                shape.TextOptions.Size = 12;              // Font size
                shape.TextOptions.Color = Color.Blue;     // Font color

                // Save the workbook to an XLSX file
                string outputPath = "ShapeTextRotated45.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while rotating shape text:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
