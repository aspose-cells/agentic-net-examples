using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Drawing.Texts;

namespace WordArtExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Add a WordArt shape with a preset style
                // Parameters: style, text, upperLeftRow, top (pixels), upperLeftColumn, left (pixels), height (pixels), width (pixels)
                Shape wordArt = worksheet.Shapes.AddWordArt(
                    PresetWordArtStyle.WordArtStyle1,
                    "Custom WordArt",
                    0,          // upper left row
                    10,         // top offset in pixels
                    0,          // upper left column
                    10,         // left offset in pixels
                    100,        // height in pixels
                    400);       // width in pixels

                // Access the text body of the WordArt shape
                FontSettingCollection textBody = wordArt.TextBody;

                // Ensure the text is exactly what we want (optional)
                textBody.Text = "Custom WordArt";

                // Create a Font object with the desired family and size
                // Using a temporary style to obtain a Font instance
                Style tempStyle = workbook.CreateStyle();
                Font customFont = tempStyle.Font;
                customFont.Name = "Arial Black";   // Custom font family
                customFont.Size = 48;              // Font size in points

                // Define which font attributes should be applied
                StyleFlag flag = new StyleFlag();
                flag.FontName = true;
                flag.FontSize = true;

                // Apply the font settings to the entire text of the WordArt
                textBody.Format(0, textBody.Text.Length, customFont, flag);

                // Save the workbook to a file
                string outputPath = "WordArtCustomFont.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"WordArt shape created successfully and saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the WordArt shape:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}