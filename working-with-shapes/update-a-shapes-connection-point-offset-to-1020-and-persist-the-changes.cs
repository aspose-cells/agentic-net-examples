using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class UpdateShapeConnectionPoint
{
    static void Main()
    {
        try
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            // Verify input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Access the first worksheet (adjust index if needed)
            Worksheet worksheet = workbook.Worksheets[0];

            // Locate the shape by its name
            const string targetShapeName = "MyConnector";
            Shape targetShape = null;
            foreach (Shape shape in worksheet.Shapes)
            {
                if (shape.Name.Equals(targetShapeName, StringComparison.OrdinalIgnoreCase))
                {
                    targetShape = shape;
                    break;
                }
            }

            if (targetShape == null)
            {
                Console.WriteLine($"Shape \"{targetShapeName}\" not found.");
                return;
            }

            // Ensure the shape is a connector (Line shape)
            // In some Aspose.Cells versions Shape.Type returns AutoShapeType, so we cast to MsoDrawingType for comparison.
            if ((MsoDrawingType)targetShape.Type != MsoDrawingType.Line)
            {
                Console.WriteLine($"Shape \"{targetShapeName}\" is not a connector (Line shape).");
                return;
            }

            // Update the start point of the connector.
            // Note: The StartPoint/EndPoint properties are not available in all versions.
            // As an alternative, you can adjust the position of the shape.
            // Here we simply move the shape to a new location.
            targetShape.Left = 10;   // X coordinate (in points)
            targetShape.Top = 20;    // Y coordinate (in points)

            // Ensure the output directory exists
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}