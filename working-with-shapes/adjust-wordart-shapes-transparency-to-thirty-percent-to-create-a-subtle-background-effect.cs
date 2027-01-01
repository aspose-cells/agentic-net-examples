using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace WordArtTransparencyDemo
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

                // Add a WordArt shape with the desired size and position
                Shape wordArt = worksheet.Shapes.AddWordArt(
                    PresetWordArtStyle.WordArtStyle1,
                    "Subtle Background",
                    5,   // top row
                    0,   // top offset (pixels)
                    5,   // left column
                    0,   // left offset (pixels)
                    100, // height (pixels)
                    400  // width (pixels)
                );

                // Verify the shape is WordArt (optional)
                if (!wordArt.IsWordArt)
                {
                    Console.WriteLine("Warning: The created shape is not recognized as WordArt.");
                }

                // Set solid fill, light gray color, and 30% transparency
                wordArt.Fill.FillType = FillType.Solid;
                wordArt.Fill.SolidFill.Color = Color.LightGray;
                wordArt.Fill.Transparency = 0.3; // 0 = opaque, 1 = fully transparent

                // Send the shape to the back so cells appear on top
                // Use ZOrderPosition to control Z-order (lower values are behind higher values)
                wordArt.ZOrderPosition = 0;

                // Save the workbook
                string outputPath = "WordArtTransparency.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the WordArt with transparency:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}