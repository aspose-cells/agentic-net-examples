// Title: Check the default RotateTextWithShape value and disable it for a TextBox shape using Aspose.Cells in C#
// Common Searches: how to read the default RotateTextWithShape setting for a shape with Aspose.Cells C# | verify RotateTextWithShape is true before changing it in Aspose.Cells .NET | C# Aspose.Cells set RotateTextWithShape property to false on a TextBox shape | Aspose.Cells shape text alignment default values example | disable shape text rotation and apply custom rotation angle with Aspose.Cells
// Tags: Aspose.Cells RotateTextWithShape default check | Aspose.Cells shape text alignment manipulation | C# TextBox shape rotation angle | Aspose.Cells modify shape text rotation property | Aspose.Cells save workbook after shape changes

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Drawing.Texts;

namespace RotateTextWithShapeCheck
{
    // The example creates a new workbook, adds a TextBox shape, reads the ShapeTextAlignment.RotateTextWithShape property to confirm its default true value, aborts if the default differs, then sets RotateTextWithShape to false, applies a 45‑degree rotation to the shape, and saves the workbook as RotateTextWithShapeCheck.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Add a TextBox shape (you can also use AddRectangle, AddShape etc.)
                // Parameters: upper left row, upper left column, top offset, left offset, width, height
                Shape shape = worksheet.Shapes.AddTextBox(1, 0, 1, 0, 150, 80);
                shape.Text = "Sample Text";

                // Access the ShapeTextAlignment object which contains the RotateTextWithShape property
                ShapeTextAlignment textAlignment = shape.TextBody.TextAlignment;

                // Verify the default value of RotateTextWithShape
                bool defaultValue = textAlignment.RotateTextWithShape;
                Console.WriteLine($"Default RotateTextWithShape value: {defaultValue}");

                // The task requires that we verify the default is true before modifying it.
                if (defaultValue != true)
                {
                    Console.WriteLine("Unexpected default value. Expected true.");
                    // Optionally, you could decide to abort or continue. Here we abort.
                    return;
                }

                // Modify the property (for demonstration we set it to false)
                textAlignment.RotateTextWithShape = false;
                Console.WriteLine("RotateTextWithShape property has been set to false.");

                // Optionally rotate the shape to see the effect
                shape.RotationAngle = 45;

                // Save the workbook to verify the changes
                string outputPath = "RotateTextWithShapeCheck.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
