using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace DisableShapeReflections
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths.
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output_no_reflection.xlsx";

            try
            {
                Workbook workbook;

                // Load existing workbook if it exists; otherwise create a sample workbook.
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");
                    workbook = CreateSampleWorkbook();
                }

                // Disable reflection for every shape in every worksheet.
                foreach (Worksheet worksheet in workbook.Worksheets)
                {
                    foreach (Shape shape in worksheet.Shapes)
                    {
                        shape.Reflection.Type = ReflectionEffectType.None;
                        shape.Reflection.Blur = 0;
                        shape.Reflection.Distance = 0;
                        shape.Reflection.Direction = 0;
                        shape.Reflection.FadeDirection = 0;
                        shape.Reflection.Size = 0;
                        shape.Reflection.Transparency = 0;
                        shape.Reflection.RotWithShape = false;

                        Console.WriteLine($"Disabled reflection for shape \"{shape.Name}\" (Type: {shape.Type}) on worksheet \"{worksheet.Name}\".");
                    }
                }

                // Save the modified workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved without shape reflections to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a sample workbook containing a few shapes with various effects.
        /// This method is used when the specified input file does not exist.
        /// </summary>
        /// <returns>A Workbook instance with sample shapes.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Name = "SampleSheet";

            // Add a rectangle with a shadow effect.
            Shape rect = ws.Shapes.AddRectangle(1, 0, 1, 0, 150, 100);
            rect.Name = "RectangleWithShadow";
            rect.ShadowEffect.PresetType = PresetShadowType.OffsetDiagonalTopRight;
            rect.ShadowEffect.Transparency = 0.3;
            rect.ShadowEffect.Blur = 10;
            rect.ShadowEffect.Distance = 5;

            // Add an ellipse (oval) with a glow effect.
            Shape ellipse = ws.Shapes.AddShape(MsoDrawingType.Oval, 2, 0, 2, 0, 120, 80);
            ellipse.Name = "EllipseWithGlow";
            ellipse.Glow.Size = 8;
            ellipse.Glow.Transparency = 0.4;

            // Add a shape with an initial reflection effect.
            Shape star = ws.Shapes.AddShape(MsoDrawingType.TextBox, 3, 0, 3, 0, 200, 60);
            star.Name = "StarWithReflection";
            star.Reflection.Type = ReflectionEffectType.HalfReflectionTouching;
            star.Reflection.Transparency = 0.5;
            star.Reflection.Size = 60;
            star.Reflection.Blur = 2;
            star.Reflection.Distance = 4;

            return wb;
        }
    }
}