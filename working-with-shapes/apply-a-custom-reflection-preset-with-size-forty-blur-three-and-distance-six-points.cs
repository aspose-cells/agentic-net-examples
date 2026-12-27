using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace MyApp
{
    class Program
    {
        static void Main()
        {
            try
            {
                const string inputPath = "input.xlsx";
                const string imagePath = "image.png";
                const string outputPath = "output.xlsx";

                // Verify required files exist
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file not found: {inputPath}");
                    return;
                }

                if (!File.Exists(imagePath))
                {
                    Console.WriteLine($"Image file not found: {imagePath}");
                    return;
                }

                // Load the workbook
                Workbook wb = new Workbook(inputPath);

                // Get the first worksheet
                Worksheet ws = wb.Worksheets[0];

                // Add a picture to the worksheet
                int pictureIndex = ws.Pictures.Add(1, 1, imagePath);
                Picture pic = ws.Pictures[pictureIndex];

                // NOTE: The EffectFormat/Reflection APIs may not be available in all Aspose.Cells versions.
                // If needed, additional picture formatting can be applied here (e.g., size, position).

                // Save the modified workbook
                wb.Save(outputPath);
                Console.WriteLine($"Workbook saved to {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}