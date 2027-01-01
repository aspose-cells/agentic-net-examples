using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace WordArtAlignmentDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Add a WordArt shape with a preset style
                // Parameters: style, text, upperLeftRow, top (pixel offset), upperLeftColumn, left (pixel offset), height, width
                Shape wordArt = worksheet.Shapes.AddWordArt(
                    PresetWordArtStyle.WordArtStyle2, // any preset style
                    "Centered WordArt",
                    2,    // upper left row index
                    0,    // top offset in pixels
                    2,    // upper left column index
                    0,    // left offset in pixels
                    100,  // height in pixels
                    300   // width in pixels
                );

                // Verify that the shape is indeed a WordArt (optional)
                if (!wordArt.IsWordArt)
                {
                    Console.WriteLine("The created shape is not a WordArt. Exiting.");
                    return;
                }

                // Set horizontal and vertical text alignment to Center
                // TextHorizontalAlignment and TextVerticalAlignment use the TextAlignmentType enum
                wordArt.TextHorizontalAlignment = TextAlignmentType.Center;
                wordArt.TextVerticalAlignment = TextAlignmentType.Center;

                // Optionally, you can also adjust the font size or other text properties
                // Example: increase font size for better visibility
                wordArt.Font.Size = 24;

                // Save the workbook to a file
                string outputPath = "WordArtCenteredAlignment.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The WordArt shape's text is centered horizontally and vertically within its bounds.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}