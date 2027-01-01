// Title: Use LINQ in C# to find Aspose.Cells shapes with RotateTextWithShape enabled and turn off text rotation
// Common Searches: C# LINQ query to select Aspose.Cells shapes where RotateTextWithShape is true | How to programmatically disable RotateTextWithShape for multiple shapes in an Excel workbook using Aspose.Cells | Iterate all worksheets and update shape text rotation flag with Aspose.Cells .NET | Bulk modify shape properties to turn off text rotation in Aspose.Cells | Find and change shapes that have RotateTextWithShape enabled using LINQ in Aspose.Cells
// Tags: LINQ shape filtering Aspose.Cells | shape text rotation flag Aspose.Cells | bulk update shape properties Excel .NET | modify shape text alignment Aspose.Cells | Aspose.Cells shape rotation management

using System;
using System.Linq;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Drawing.Texts;

namespace RotateTextWithShapeDemo
{
    // The example loads an Excel workbook, uses LINQ to flatten shapes from all worksheets, selects those whose TextBody.TextAlignment.RotateTextWithShape property is true, sets the property to false for each shape, and saves the workbook with the updated rotation settings.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input workbook. Adjust the path as needed.
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            // Load the workbook.
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook loaded from \"{inputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }

            // Use LINQ to flatten all shapes from all worksheets.
            var allShapes = workbook.Worksheets
                                    .Cast<Worksheet>()
                                    .SelectMany(ws => ws.Shapes.Cast<Shape>());

            // Select shapes where RotateTextWithShape is true.
            var shapesWithRotation = allShapes
                .Where(shape => shape.TextBody != null &&
                                shape.TextBody.TextAlignment != null &&
                                shape.TextBody.TextAlignment.RotateTextWithShape)
                .ToList();

            Console.WriteLine($"Found {shapesWithRotation.Count} shape(s) with RotateTextWithShape = true.");

            // Disable rotation for each selected shape.
            foreach (var shape in shapesWithRotation)
            {
                shape.TextBody.TextAlignment.RotateTextWithShape = false;
                Console.WriteLine($"Disabled RotateTextWithShape for shape ID {shape.Id} on worksheet \"{shape.Worksheet.Name}\".");
            }

            // Save the modified workbook.
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}
