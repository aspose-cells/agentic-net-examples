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
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            // Verify that the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the existing workbook
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Iterate through all shapes on the worksheet
                    foreach (Shape shape in sheet.Shapes)
                    {
                        // Process only shapes that support 3‑D formatting
                        if (shape.ThreeDFormat != null)
                        {
                            try
                            {
                                // The ThreeDFormat properties (Depth, RotationX, etc.) may not be
                                // available in older Aspose.Cells versions. To keep the code
                                // compatible across versions, we avoid compile‑time references
                                // and use reflection to set them when they exist.

                                var threeD = shape.ThreeDFormat;

                                // Helper to set a property via reflection safely
                                void SetProperty(string name, object value)
                                {
                                    var prop = threeD.GetType().GetProperty(name);
                                    if (prop != null && prop.CanWrite)
                                    {
                                        prop.SetValue(threeD, value);
                                    }
                                }

                                // Reset common 3‑D attributes if the corresponding properties exist
                                SetProperty("Depth", 0);
                                SetProperty("RotationX", 0);
                                SetProperty("RotationY", 0);
                                SetProperty("RotationZ", 0);
                                SetProperty("BevelTop", null);
                                SetProperty("BevelBottom", null);
                                SetProperty("Lighting", null);
                                SetProperty("Material", null);
                            }
                            catch (Exception exShape)
                            {
                                // Log but continue processing other shapes
                                Console.WriteLine($"Warning: Unable to modify 3‑D format for shape \"{shape.Name}\": {exShape.Message}");
                            }
                        }
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Handle any runtime errors gracefully
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}