using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                const string inputPath = "input.xlsx";
                const string outputPath = "output.xlsx";

                // Load existing workbook or create a new one if the file does not exist.
                Workbook workbook = File.Exists(inputPath) ? new Workbook(inputPath) : new Workbook();

                // Access the first worksheet.
                Worksheet sheet = workbook.Worksheets[0];

                // Add a rectangle shape to the worksheet.
                // Parameters: shape type, upper left row, upper left column, top offset, left offset, height, width.
                Shape originalShape = sheet.Shapes.AddShape(
                    MsoDrawingType.Rectangle, 1, 1, 0, 0, 100, 50);

                // Clone the rectangle shape using AddCopy (requires position parameters).
                Shape clonedShape = sheet.Shapes.AddCopy(originalShape, 3, 3, 0, 0);

                // Count the total number of shapes on the worksheet.
                int totalShapeCount = sheet.Shapes.Count;

                // Output the result.
                Console.WriteLine($"Total shape count on the worksheet: {totalShapeCount}");
                Console.WriteLine($"Original shape ID: {originalShape.Name}");
                Console.WriteLine($"Cloned shape ID: {clonedShape.Name}");

                // Save the workbook.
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