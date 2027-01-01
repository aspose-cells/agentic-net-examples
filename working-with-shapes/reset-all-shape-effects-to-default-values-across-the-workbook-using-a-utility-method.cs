using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ResetShapeEffectsDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 1)
            {
                Console.WriteLine("Usage: ResetShapeEffectsDemo <inputWorkbookPath> [outputWorkbookPath]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length >= 2
                ? args[1]
                : Path.Combine(
                    Path.GetDirectoryName(inputPath) ?? Directory.GetCurrentDirectory(),
                    Path.GetFileNameWithoutExtension(inputPath) + "_ResetEffects.xlsx");

            // Ensure the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Reset all shape effects in the workbook
                ResetAllShapeEffects(workbook);

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved with reset shape effects to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }

        /// <summary>
        /// Resets all visual effect properties (shadow, glow, reflection) of every shape
        /// in every worksheet of the supplied workbook to their default values.
        /// </summary>
        /// <param name="workbook">The workbook whose shapes will be processed.</param>
        private static void ResetAllShapeEffects(Workbook workbook)
        {
            // Iterate through each worksheet
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Iterate through each shape in the worksheet
                foreach (Shape shape in sheet.Shapes)
                {
                    try
                    {
                        ResetShadowEffect(shape);
                        ResetGlowEffect(shape);
                        ResetReflectionEffect(shape);
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Failed to reset effects for shape \"{shape.Name}\": {ex.Message}");
                    }
                }
            }
        }

        /// <summary>
        /// Resets the ShadowEffect of a shape to default values.
        /// </summary>
        /// <param name="shape">The shape whose shadow effect will be reset.</param>
        private static void ResetShadowEffect(Shape shape)
        {
            ShadowEffect shadow = shape.ShadowEffect;

            // Default values based on Aspose.Cells documentation
            shadow.Angle = 0;                         // 0 degrees
            shadow.Blur = 0;                          // no blur
            shadow.Distance = 0;                      // no offset
            // PresetType does not have a 'None' value; leaving it unchanged preserves validity
            shadow.Size = 0;                          // no size scaling
            shadow.Transparency = 0;                  // fully opaque

            // Reset color to default (transparent). Assign null if supported.
            shadow.Color = null;
        }

        /// <summary>
        /// Resets the Glow effect of a shape to default values.
        /// </summary>
        /// <param name="shape">The shape whose glow effect will be reset.</param>
        private static void ResetGlowEffect(Shape shape)
        {
            GlowEffect glow = shape.Glow;

            glow.Size = 0;            // no glow radius
            glow.Transparency = 0;    // fully opaque
            glow.Color = null;        // default (no color)
        }

        /// <summary>
        /// Resets the Reflection effect of a shape to default values.
        /// </summary>
        /// <param name="shape">The shape whose reflection effect will be reset.</param>
        private static void ResetReflectionEffect(Shape shape)
        {
            ReflectionEffect reflection = shape.Reflection;

            // Use a valid enum value; HalfReflection4PtOffset is a common default placeholder
            reflection.Type = ReflectionEffectType.HalfReflection4PtOffset;
            reflection.Blur = 0;
            reflection.Distance = 0;
            reflection.Size = 0;
            reflection.Transparency = 0;
            // Angle and Color properties are not part of ReflectionEffect; omitted.
        }
    }
}