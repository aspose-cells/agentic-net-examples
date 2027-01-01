using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeRotationDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Add a rectangle shape at cell B2 (row 1, column 1) with size 100x100 points
                Shape shape = worksheet.Shapes.AddShape(
                    MsoDrawingType.Rectangle, // shape type
                    1, 1,                     // upper left row, column
                    0, 0,                     // top and left offsets
                    100, 100);                // height and width in points

                // Set basic shape properties
                shape.Text = "Diagonal Shape";

                // Note: Fill.ForeColor and Line.ForeColor are not available in this API version.
                // If needed, set fill pattern and colors using the appropriate properties supported by your Aspose.Cells version.

                // Rotate the shape 90 degrees (clockwise)
                shape.RotationAngle = 90f;

                // Save the workbook
                string outputPath = "ShapeRotationDemo.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"Shape rotation angle set to {shape.RotationAngle} degrees.");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing
                Console.Error.WriteLine("An error occurred while creating the workbook or setting the shape rotation:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}