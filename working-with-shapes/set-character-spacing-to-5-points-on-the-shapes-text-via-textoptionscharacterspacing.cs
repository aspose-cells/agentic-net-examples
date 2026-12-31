using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace SetShapeCharacterSpacing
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

                // Add a rectangle shape to the worksheet
                // Parameters: upper left row, upper left column, upper left offset X, upper left offset Y, width, height
                Shape shape = worksheet.Shapes.AddRectangle(2, 1, 0, 0, 200, 100);

                // Set the text of the shape
                shape.Text = "Aspose.Cells Character Spacing Demo";

                // Set character spacing to 5 points via TextOptions.Spacing
                shape.TextOptions.Spacing = 5.0;

                // Optional: verify the setting by reading it back
                Console.WriteLine($"Character spacing set to: {shape.TextOptions.Spacing} points");

                // Save the workbook to a file
                string outputPath = "ShapeCharacterSpacingDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}