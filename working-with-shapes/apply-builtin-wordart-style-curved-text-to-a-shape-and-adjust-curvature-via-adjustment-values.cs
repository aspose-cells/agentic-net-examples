using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace WordArtCurvedTextDemo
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

                // Add a WordArt shape with a built‑in style.
                // PresetWordArtStyle.WordArtStyle1 is a simple WordArt; you can choose any style you prefer.
                // Parameters: style, text, upperLeftRow, top, upperLeftColumn, left, height, width
                Shape wordArt = worksheet.Shapes.AddWordArt(
                    PresetWordArtStyle.WordArtStyle1,
                    "Curved Text Example",
                    2,      // topRow
                    0,      // top offset (pixels)
                    2,      // leftColumn
                    0,      // left offset (pixels)
                    100,    // height (pixels)
                    400);   // width (pixels)

                // Verify that the shape is recognized as WordArt
                Console.WriteLine("IsWordArt: " + wordArt.IsWordArt);

                // NOTE: Aspose.Cells for .NET does not expose an Adjustments collection for WordArt shapes.
                // Curvature adjustments are not directly supported via the API. The shape can still be styled
                // using the preset WordArt styles.

                // Optionally, you can change the shape's rotation or other properties.
                wordArt.RotationAngle = 0; // keep it horizontal

                // Save the workbook to a file
                string outputPath = "WordArtCurvedTextDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}