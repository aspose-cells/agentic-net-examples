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
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";
            string sourceShapeName = "SourceShape";
            string targetShapeName = "TargetShape";

            try
            {
                // Verify input file exists
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file '{inputPath}' not found.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Retrieve source and target shapes by name
                Shape sourceShape = worksheet.Shapes[sourceShapeName];
                Shape targetShape = worksheet.Shapes[targetShapeName];

                // Validate shapes
                if (sourceShape == null || targetShape == null)
                {
                    Console.WriteLine("Source or target shape not found in the worksheet.");
                    return;
                }

                try
                {
                    // Use dynamic to avoid compile‑time dependency on the Reflection type
                    dynamic sourceReflection = sourceShape.Reflection;
                    dynamic targetReflection = targetShape.Reflection;

                    // Copy reflection properties from source to target
                    targetReflection.BlurRadius = sourceReflection.BlurRadius;
                    targetReflection.Size = sourceReflection.Size;
                    targetReflection.Transparency = sourceReflection.Transparency;
                    targetReflection.Distance = sourceReflection.Distance;
                    targetReflection.Direction = sourceReflection.Direction;
                    targetReflection.RotateWithShape = sourceReflection.RotateWithShape;
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error copying reflection properties: {ex.Message}");
                    return;
                }

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the updated workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}