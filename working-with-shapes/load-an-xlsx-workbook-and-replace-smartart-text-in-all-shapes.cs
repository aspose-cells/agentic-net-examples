using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace SmartArtTextReplacer
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

            // Verify that the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: \"{inputPath}\"");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets
                foreach (Worksheet worksheet in workbook.Worksheets)
                {
                    ShapeCollection shapes = worksheet.Shapes;

                    // Iterate through all shapes in the worksheet
                    for (int i = 0; i < shapes.Count; i++)
                    {
                        Shape shape = shapes[i];

                        // Process only SmartArt shapes
                        if (shape.IsSmartArt)
                        {
                            // Cast to SmartArtShape to access SmartArt specific methods
                            SmartArtShape smartArt = shape as SmartArtShape;
                            if (smartArt == null)
                                continue; // Safety check

                            // Convert the SmartArt to a GroupShape (contains the actual drawing elements)
                            GroupShape groupShape = smartArt.GetResultOfSmartArt();
                            if (groupShape == null)
                            {
                                Console.WriteLine($"Unable to convert SmartArt at index {i} on sheet \"{worksheet.Name}\".");
                                continue;
                            }

                            // Retrieve the individual shapes that make up the SmartArt
                            Shape[] innerShapes = groupShape.GetGroupedShapes();
                            if (innerShapes == null)
                                continue;

                            // Replace text in each inner shape that supports text (e.g., AutoShape)
                            foreach (Shape innerShape in innerShapes)
                            {
                                try
                                {
                                    // AutoShape types have a valid AutoShapeType (not Unknown)
                                    if (innerShape.AutoShapeType != AutoShapeType.Unknown)
                                    {
                                        innerShape.Text = "Replaced SmartArt Text";
                                    }
                                }
                                catch (Exception ex)
                                {
                                    Console.WriteLine($"Failed to modify shape text: {ex.Message}");
                                }
                            }

                            // Note: The original SmartArt shape remains; the modified group shape coexists.
                        }
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}