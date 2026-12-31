using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using System.Drawing;

namespace ShapeGlowValidator
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Expected arguments:
        ///   args[0] - Path to the input Excel file (any supported format).
        ///   args[1] - Path where the validated XLSX file will be saved.
        /// If arguments are missing, the program uses default file names in the executable directory.
        /// </summary>
        static void Main(string[] args)
        {
            try
            {
                // Resolve input and output paths
                string exeDir = AppDomain.CurrentDomain.BaseDirectory;
                string inputPath = args.Length > 0 ? args[0] : Path.Combine(exeDir, "input.xlsx");
                string outputPath = args.Length > 1 ? args[1] : Path.Combine(exeDir, "validated_output.xlsx");

                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file not found at '{inputPath}'.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                bool allShapesHaveGlow = true;

                // Iterate through each worksheet and each shape
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    ShapeCollection shapes = sheet.Shapes;
                    for (int i = 0; i < shapes.Count; i++)
                    {
                        Shape shape = shapes[i];
                        GlowEffect glow = shape.Glow;

                        // Determine if a glow effect is effectively defined.
                        // A glow is considered defined when its size is greater than 0
                        // and a non‑transparent color is assigned.
                        bool hasValidSize = glow.Size > 0;
                        bool hasValidColor = glow.Color != null && glow.Color.Color != Color.Empty && glow.Transparency < 1.0;

                        if (!hasValidSize || !hasValidColor)
                        {
                            allShapesHaveGlow = false;
                            Console.WriteLine($"Shape '{shape.Name}' (Index {i}) on sheet '{sheet.Name}' lacks a proper glow effect.");

                            // Apply a default glow so that the workbook can be exported safely.
                            // Default: Yellow glow, size 5 points, 30% transparency.
                            glow.Size = 5;
                            CellsColor defaultColor = workbook.CreateCellsColor();
                            defaultColor.Color = Color.Yellow;
                            glow.Color = defaultColor;
                            glow.Transparency = 0.3;

                            Console.WriteLine($"  -> Applied default glow (Size=5, Color=Yellow, Transparency=0.3).");
                        }
                    }
                }

                if (allShapesHaveGlow)
                {
                    Console.WriteLine("All shapes already have a valid glow effect.");
                }
                else
                {
                    Console.WriteLine("Missing glow effects were added with default values.");
                }

                // Save the workbook as XLSX
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook successfully saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}