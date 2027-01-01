using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Drawing.Texts;

namespace AsposeCellsWordArtShadowDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Add a WordArt shape with a built‑in style that already contains a shadow.
                //    PresetWordArtStyle.WordArtStyle1 = "Fill - Black, Text 1, Shadow"
                // -----------------------------------------------------------------
                // Parameters: style, text, upperLeftRow, top, upperLeftColumn, left, height, width
                Shape wordArt = worksheet.Shapes.AddWordArt(
                    PresetWordArtStyle.WordArtStyle1, // built‑in shadowed style
                    "Aspose.Cells WordArt",           // displayed text
                    2,    // upper left row index
                    0,    // vertical offset (pixels) from the row
                    2,    // upper left column index
                    0,    // horizontal offset (pixels) from the column
                    100,  // height (pixels)
                    400   // width (pixels)
                );

                // -----------------------------------------------------------------
                // 3. Verify that the shape is indeed a WordArt object
                // -----------------------------------------------------------------
                Console.WriteLine("Is the shape WordArt? " + wordArt.IsWordArt);

                // -----------------------------------------------------------------
                // 4. Apply a custom shadow and manually adjust its offset.
                // -----------------------------------------------------------------
                ShadowEffect shadow = wordArt.ShadowEffect;

                // Use a custom shadow
                shadow.PresetType = PresetShadowType.Custom;

                // Manually set the offset:
                //   Distance = 8 points (approx. 8/72 inches)
                //   Angle = 135 degrees (bottom‑right diagonal)
                shadow.Distance = 8;          // distance in points
                shadow.Angle = 135;           // direction angle in degrees

                // Optionally adjust other shadow properties
                shadow.Blur = 4;               // blur radius in points
                shadow.Transparency = 0.4;     // 40% transparent

                // Set shadow color using a CellsColor instance created from the workbook
                CellsColor shadowColor = workbook.CreateCellsColor();
                shadowColor.Color = System.Drawing.Color.Gray;
                shadow.Color = shadowColor;

                // -----------------------------------------------------------------
                // 5. Save the workbook to a file
                // -----------------------------------------------------------------
                string outputPath = "WordArtShadowDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}