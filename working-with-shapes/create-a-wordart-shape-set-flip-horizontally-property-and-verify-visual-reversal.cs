using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace WordArtFlipDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Add a WordArt shape with a preset style
                // Parameters: style, text, topRow, top (pixel offset), leftColumn, left (pixel offset), height, width
                Shape wordArt = worksheet.Shapes.AddWordArt(
                    PresetWordArtStyle.WordArtStyle2, // preset style
                    "Flip Me!",                      // displayed text
                    2, 0,                            // top row and vertical offset
                    2, 0,                            // left column and horizontal offset
                    100, 300);                       // height and width in pixels

                Console.WriteLine("Is the created shape WordArt? " + wordArt.IsWordArt);

                // Aspose.Cells does not expose a direct FlipHorizontal property for Shape.
                // As an alternative, you can rotate the shape 180 degrees which visually mirrors it.
                // For true horizontal flip, this feature is not available in the current API version.
                wordArt.RotationAngle = 180; // Rotate 180° to simulate a flip effect
                Console.WriteLine("RotationAngle set to: " + wordArt.RotationAngle);

                // Save the workbook
                string outputPath = "WordArtFlipDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'. Open the file in Excel to see the effect.");

                // Reload the workbook only if the file exists
                if (File.Exists(outputPath))
                {
                    try
                    {
                        Workbook reloaded = new Workbook(outputPath);
                        Shape reloadedShape = reloaded.Worksheets[0].Shapes[0];
                        Console.WriteLine("Reloaded shape RotationAngle value: " + reloadedShape.RotationAngle);
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine("Error reloading workbook: " + ex.Message);
                    }
                }
                else
                {
                    Console.WriteLine($"File '{outputPath}' not found; cannot reload.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}