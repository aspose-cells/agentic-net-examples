using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        try
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            // Load workbook if it exists; otherwise create a new one.
            Workbook workbook = File.Exists(inputPath) ? new Workbook(inputPath) : new Workbook();

            Worksheet sheet = workbook.Worksheets[0];

            // Ensure there is at least one shape; create a placeholder if none exist.
            Shape originalShape;
            if (sheet.Shapes.Count > 0)
            {
                originalShape = sheet.Shapes[0];
            }
            else
            {
                // Add a simple rectangle shape as a placeholder.
                originalShape = sheet.Shapes.AddShape(MsoDrawingType.Rectangle, 2, 2, 0, 0, 100, 50);
            }

            // Determine target position (shift 5 columns to the right).
            int targetRow = originalShape.UpperLeftRow;
            int targetColumn = originalShape.UpperLeftColumn + 5;

            // Clone the shape onto the same worksheet at the target location.
            // AddCopy requires height and width parameters in addition to row/column.
            Shape clonedShape = sheet.Shapes.AddCopy(
                originalShape,
                targetRow,
                targetColumn,
                originalShape.Height,
                originalShape.Width);

            // Modify the reflection effect of the cloned shape.
            ReflectionEffect reflection = clonedShape.Reflection;
            if (reflection != null)
            {
                reflection.Blur = 5f;           // blur radius of the reflection
                reflection.Size = 0.5f;         // size (scale) of the reflection
                reflection.Transparency = 0.3f; // transparency level
                reflection.Distance = 0.2f;     // distance from the shape
            }

            // Save the workbook with the cloned shape.
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}