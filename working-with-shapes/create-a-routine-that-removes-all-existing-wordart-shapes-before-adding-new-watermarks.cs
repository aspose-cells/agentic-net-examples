using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace RemoveWordArtAndAddWatermark
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Usage:
        ///   RemoveWordArtAndAddWatermark.exe [inputFilePath] [outputFilePath]
        /// If no arguments are supplied, the program looks for "input.xlsx" in the
        /// executable directory and writes the result to "output.xlsx".
        /// </summary>
        static void Main(string[] args)
        {
            // Resolve input and output file paths
            string inputPath = args.Length > 0 ? args[0] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "input.xlsx");
            string outputPath = args.Length > 1 ? args[1] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "output.xlsx");

            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file not found at '{inputPath}'.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Process each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    ShapeCollection shapes = sheet.Shapes;

                    // Remove existing WordArt shapes (iterate backwards because removal shifts indexes)
                    for (int i = shapes.Count - 1; i >= 0; i--)
                    {
                        Shape shape = shapes[i];
                        if (shape.IsWordArt)
                        {
                            shapes.RemoveAt(i);
                            Console.WriteLine($"Removed WordArt shape '{shape.Name}' from sheet '{sheet.Name}'.");
                        }
                    }

                    // Add a new watermark as WordArt
                    const string watermarkText = "CONFIDENTIAL";
                    const int topRow = 5;      // starting row index (0‑based)
                    const int top = 0;        // pixel offset from topRow
                    const int leftColumn = 2; // starting column index (0‑based)
                    const int left = 0;       // pixel offset from leftColumn
                    const int height = 200;   // height in pixels
                    const int width = 600;    // width in pixels

                    Shape watermark = shapes.AddWordArt(
                        PresetWordArtStyle.WordArtStyle1,
                        watermarkText,
                        topRow,
                        top,
                        leftColumn,
                        left,
                        height,
                        width);

                    // Configure appearance: semi‑transparent, no outline, rotated.
                    watermark.RotationAngle = -45;          // degrees
                    watermark.Fill.Transparency = 0.8;      // 80 % transparent
                    // Outline removal: setting line weight to 0 effectively hides it
                    watermark.Line.Weight = 0;

                    // Send the shape to the back so it does not obscure data.
                    watermark.ZOrderPosition = 0;

                    Console.WriteLine($"Added watermark to sheet '{sheet.Name}'.");
                }

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An unexpected error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}