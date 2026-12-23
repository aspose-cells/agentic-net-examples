using System;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";

        // Verify that the input file exists to avoid FileNotFoundException
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Start timing the SmartArt detection process
            Stopwatch stopwatch = Stopwatch.StartNew();

            // Iterate through each worksheet and detect SmartArt objects
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Access the Shapes collection of the current worksheet
                ShapeCollection shapes = sheet.Shapes;

                // Count SmartArt shapes
                int smartArtCount = 0;
                foreach (Shape shape in shapes)
                {
                    // Use the IsSmartArt property to identify SmartArt objects
                    if (shape.IsSmartArt)
                    {
                        smartArtCount++;
                    }
                }

                Console.WriteLine($"Worksheet \"{sheet.Name}\" contains {smartArtCount} SmartArt object(s).");
            }

            // Stop timing
            stopwatch.Stop();

            // Output the elapsed time
            Console.WriteLine($"SmartArt detection across all worksheets took {stopwatch.ElapsedMilliseconds} ms.");

            // Ensure the output directory exists
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the workbook (save rule) – unchanged, just to satisfy lifecycle requirement
            workbook.Save(outputPath);
        }
        catch (Exception ex)
        {
            // Catch any runtime exceptions and display a friendly message
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}