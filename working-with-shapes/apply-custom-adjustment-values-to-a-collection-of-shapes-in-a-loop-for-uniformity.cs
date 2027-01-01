using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeAdjustValuesDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output workbook
            const string outputPath = "ShapeAdjustValuesDemo.xlsx";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Add a few auto shapes that support adjustment guides
                // Chevron (has one adjust guide), Callout (has two), and Cloud (has three)
                worksheet.Shapes.AddAutoShape(AutoShapeType.Chevron, 5, 5, 0, 0, 200, 100);
                // Use a valid callout shape type (e.g., LineCalloutNoBorder2) that supports adjustment guides
                worksheet.Shapes.AddAutoShape(AutoShapeType.LineCalloutNoBorder2, 5, 120, 0, 0, 200, 100);
                worksheet.Shapes.AddAutoShape(AutoShapeType.Cloud, 5, 235, 0, 0, 200, 100);

                // Define the custom adjustment value we want to apply uniformly
                // For demonstration we use 0.3 (30%). Adjust as needed.
                const double customAdjustValue = 0.3;

                // Iterate over all shapes in the worksheet
                foreach (Shape shape in worksheet.Shapes)
                {
                    // Only shapes that expose a Geometry object have adjustment guides
                    Geometry geometry = shape.Geometry;
                    if (geometry == null)
                    {
                        Console.WriteLine($"Shape '{shape.Name}' does not have geometry. Skipping.");
                        continue;
                    }

                    ShapeGuideCollection guides = geometry.ShapeAdjustValues;
                    if (guides == null || guides.Count == 0)
                    {
                        Console.WriteLine($"Shape '{shape.Name}' has no adjustment guides. Skipping.");
                        continue;
                    }

                    Console.WriteLine($"Applying custom adjustment to shape '{shape.Name}' (type: {shape.AutoShapeType})");

                    // Apply the same custom value to every guide in the collection
                    for (int i = 0; i < guides.Count; i++)
                    {
                        guides[i].Value = customAdjustValue;
                        Console.WriteLine($"  Guide {i + 1}/{guides.Count}: set to {customAdjustValue}");
                    }
                }

                // Save the workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing shapes:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}