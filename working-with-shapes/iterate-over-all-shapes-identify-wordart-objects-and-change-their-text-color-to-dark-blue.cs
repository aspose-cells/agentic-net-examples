using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsWordArtColorChanger
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath;
            string outputPath;

            if (args.Length >= 1 && !string.IsNullOrWhiteSpace(args[0]))
            {
                inputPath = args[0];
            }
            else
            {
                inputPath = "input.xlsx";
                Console.WriteLine("No input file argument supplied. Using default: " + inputPath);
            }

            if (args.Length >= 2 && !string.IsNullOrWhiteSpace(args[1]))
            {
                outputPath = args[1];
            }
            else
            {
                outputPath = "output.xlsx";
                Console.WriteLine("No output file argument supplied. Using default: " + outputPath);
            }

            // Verify that the input file exists
            if (!System.IO.File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Iterate through each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Get the collection of shapes on the worksheet
                    ShapeCollection shapes = sheet.Shapes;

                    // Iterate over all shapes
                    for (int i = 0; i < shapes.Count; i++)
                    {
                        Shape shape = shapes[i];

                        // Check if the shape is a WordArt object
                        if (shape.IsWordArt)
                        {
                            // Change the text color to dark blue
                            // For WordArt the Font property controls the text appearance
                            shape.Font.Color = Color.DarkBlue;

                            Console.WriteLine($"WordArt shape at index {i} on sheet \"{sheet.Name}\" color changed to DarkBlue.");
                        }
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An exception occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}