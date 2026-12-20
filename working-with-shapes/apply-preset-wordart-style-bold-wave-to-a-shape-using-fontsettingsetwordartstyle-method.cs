// Title: Apply the Bold Wave WordArt preset to a TextBox shape using FontSetting.SetWordArtStyle in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set WordArt style on a textbox shape | How to use FontSetting.SetWordArtStyle to apply Bold Wave WordArt in .NET | Apply preset WordArtStyle7 to a shape's text body with Aspose.Cells | C# example for adding WordArt to a worksheet shape using Aspose.Cells | Saving a workbook after applying WordArt style to a textbox in Aspose.Cells
// Tags: FontSetting.SetWordArtStyle preset WordArtStyle7 | apply WordArt style to TextBox shape Aspose.Cells | Aspose.Cells C# shape text body WordArt | preset Bold Wave WordArt Aspose.Cells | save workbook after WordArt styling Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Drawing.Texts;

namespace ApplyWordArtStyleDemo
{
    // The example creates a new workbook, adds a TextBox shape, sets its text, applies the Bold Wave‑like preset WordArtStyle7 via FontSettingCollection.SetWordArtStyle, and saves the file as BoldWaveWordArtDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the resulting workbook will be saved
            const string outputPath = "BoldWaveWordArtDemo.xlsx";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Add a TextBox shape to the worksheet.
                // Parameters: upperLeftRow, top (pixels), upperLeftColumn, left (pixels), height (pixels), width (pixels)
                Shape textBox = worksheet.Shapes.AddTextBox(2, 20, 2, 20, 150, 400);

                // 3. Access the FontSettingCollection (TextBody) of the shape
                FontSettingCollection fontSettings = textBox.TextBody;

                // 4. Set the text that will receive the WordArt style
                fontSettings.Text = "Bold Wave WordArt";

                // 5. Apply the preset WordArt style.
                // The enum does not contain a literal named "BoldWave", but the closest visual preset is WordArtStyle7.
                // Replace with the appropriate enum value if a dedicated "BoldWave" style exists in newer SDK versions.
                fontSettings.SetWordArtStyle(PresetWordArtStyle.WordArtStyle7);

                // 6. Save the workbook to visualize the result
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The TextBox now displays the text with the selected WordArt style.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while applying the WordArt style:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
