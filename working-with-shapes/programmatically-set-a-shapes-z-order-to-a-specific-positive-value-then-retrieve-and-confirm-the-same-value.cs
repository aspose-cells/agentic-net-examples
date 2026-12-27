// Title: How to set and read a shape's ZOrderPosition in an Excel worksheet using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set shape Z-order to specific layer index | retrieve ZOrderPosition of a rectangle shape in Aspose.Cells workbook | C# example for adjusting shape layering order in Excel with Aspose.Cells | verify shape Z-order after saving workbook using Aspose.Cells .NET | set shape front-to-back order programmatically in Aspose.Cells
// Tags: Aspose.Cells ZOrderPosition property usage | C# adjust Excel shape layering with Aspose | Aspose.Cells rectangle shape layering index | Save workbook preserving shape layering Aspose | Excel shape stacking order .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeZOrderDemo
{
    // Creates a new workbook, adds a rectangle shape to the first worksheet, sets its ZOrderPosition to a specified positive integer, reads back the property to confirm it matches, and saves the workbook as an .xlsx file.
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
                // Parameters: upper left row, upper left column, top, left, width, height (all in pixels)
                Shape shape = worksheet.Shapes.AddRectangle(5, 5, 0, 0, 150, 100);

                // Desired Z-order position (must be a non‑negative integer)
                // 0 = backmost, larger numbers are closer to the front
                int desiredZOrder = 5;

                // Set the Z-order position
                shape.ZOrderPosition = desiredZOrder;
                Console.WriteLine($"Shape ZOrderPosition set to {desiredZOrder}.");

                // Retrieve the Z-order position to confirm
                int actualZOrder = shape.ZOrderPosition;
                Console.WriteLine($"Shape ZOrderPosition retrieved as {actualZOrder}.");

                // Verify that the set and retrieved values match
                if (actualZOrder == desiredZOrder)
                {
                    Console.WriteLine("SUCCESS: The shape's Z-order position matches the expected value.");
                }
                else
                {
                    Console.WriteLine($"FAILURE: Expected Z-order {desiredZOrder}, but got {actualZOrder}.");
                }

                // Save the workbook to verify that the shape persists with the correct Z-order
                string outputPath = "ShapeZOrderDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Any exception should be reported; do not hide failures
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
