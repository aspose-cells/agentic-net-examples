using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Drawing.Texts;

namespace ApplyWordArtStyle
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Add a TextBox shape to the worksheet.
                //    Parameters: topRow, top (pixels), leftColumn, left (pixels), height, width.
                // -----------------------------------------------------------------
                TextBox textBox = worksheet.Shapes.AddTextBox(
                    topRow: 1,      // Upper left row index
                    top: 10,        // Vertical offset in pixels
                    leftColumn: 1, // Upper left column index
                    left: 10,       // Horizontal offset in pixels
                    height: 100,    // Height in pixels
                    width: 300);    // Width in pixels

                // Set the initial text of the TextBox.
                textBox.Text = "Hello Aspose!";

                // -----------------------------------------------------------------
                // 3. Access the FontSettingCollection (TextBody) of the shape.
                // -----------------------------------------------------------------
                FontSettingCollection fontSettings = textBox.TextBody;

                // -----------------------------------------------------------------
                // 4. Apply a preset WordArt style to the text.
                //    The reference lists PresetWordArtStyle enum values (WordArtStyle1‑20).
                //    There is no explicit "Wave" style in the enum, so we use
                //    WordArtStyle7 as a representative style that demonstrates
                //    a gradient fill with visual effect similar to a wave.
                // -----------------------------------------------------------------
                fontSettings.SetWordArtStyle(PresetWordArtStyle.WordArtStyle7);

                // -----------------------------------------------------------------
                // 5. Save the workbook to verify the result.
                // -----------------------------------------------------------------
                string outputPath = "WordArtStyleApplied.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while applying the WordArt style:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}