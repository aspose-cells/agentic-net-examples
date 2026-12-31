using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace WordArtWatermarkSaver
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths.
            string inputPath;
            string outputPath;

            if (args.Length >= 2)
            {
                inputPath = args[0];
                outputPath = args[1];
            }
            else
            {
                // Default file names placed in the same directory as the executable.
                string exeDir = AppDomain.CurrentDomain.BaseDirectory;
                inputPath = Path.Combine(exeDir, "InputWithWatermark.xlsx");
                outputPath = Path.Combine(exeDir, "OutputPreservedWatermark.xlsx");
                Console.WriteLine("Usage: WordArtWatermarkSaver <inputPath> <outputPath>");
                Console.WriteLine("No arguments supplied, using defaults:");
                Console.WriteLine($"  Input : {inputPath}");
                Console.WriteLine($"  Output: {outputPath}");
            }

            // Validate input file existence.
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file not found at '{inputPath}'.");
                return;
            }

            try
            {
                // Load the workbook that already contains WordArt watermarks.
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets and their shapes.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Console.WriteLine($"Processing worksheet: {sheet.Name}");

                    foreach (Shape shape in sheet.Shapes)
                    {
                        // Identify WordArt shapes.
                        if (shape.IsWordArt)
                        {
                            Console.WriteLine($"  Found WordArt shape: Text=\"{shape.Text}\"");
                            // Output key attributes (using Top and Left for position).
                            Console.WriteLine($"    Position: Top={shape.Top}, Left={shape.Left}");
                            Console.WriteLine($"    Size   : Height={shape.Height} px, Width={shape.Width} px");
                            Console.WriteLine($"    Rotation: {shape.RotationAngle} degrees");
                            Console.WriteLine($"    Fill Type: {shape.Fill.FillType}");
                            Console.WriteLine($"    Line Visible: {shape.HasLine}");
                        }
                        else
                        {
                            Console.WriteLine($"  Non‑WordArt shape encountered (type: {shape.AutoShapeType}).");
                        }
                    }
                }

                // Save the workbook as XLSX. All shape attributes, including WordArt formatting,
                // are retained automatically by Aspose.Cells.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}