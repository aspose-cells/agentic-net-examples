using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace WordArtReflectionHtmlExport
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
                Worksheet sheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Add a WordArt shape.
                // -----------------------------------------------------------------
                // Parameters: style, text, topRow, top, leftColumn, left, height, width
                Shape wordArt = sheet.Shapes.AddWordArt(
                    PresetWordArtStyle.WordArtStyle1,
                    "Aspose.Cells WordArt",
                    2,      // top row
                    10,     // top offset (pixels)
                    2,      // left column
                    10,     // left offset (pixels)
                    100,    // height (pixels)
                    400);   // width (pixels)

                // -----------------------------------------------------------------
                // 3. Apply a gradient fill to the WordArt.
                // -----------------------------------------------------------------
                FillFormat fill = wordArt.Fill;
                fill.FillType = FillType.Gradient;
                // Define a linear two‑color gradient (horizontal style, variant = 1)
                fill.SetTwoColorGradient(Color.Red, Color.Blue, GradientStyleType.Horizontal, 1);

                // -----------------------------------------------------------------
                // 4. Apply a reflection effect.
                // -----------------------------------------------------------------
                ReflectionEffect reflection = wordArt.Reflection;
                // Set reflection type (using the correct enum)
                reflection.Type = ReflectionEffectType.Custom;
                // Adjust transparency (0 = opaque, 1 = fully transparent).
                reflection.Transparency = 0.5;
                // Size as a proportion of the original shape height (50%).
                reflection.Size = 0.5;
                // Distance between shape and its reflection.
                reflection.Distance = 0.0;

                // -----------------------------------------------------------------
                // 5. Prepare HTML save options.
                // -----------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    PresentationPreference = true,
                    ExportActiveWorksheetOnly = true
                };
                // Note: ExportShapesAsSvg is not available in the current API version.

                // -----------------------------------------------------------------
                // 6. Save the workbook as HTML.
                // -----------------------------------------------------------------
                string htmlPath = "WordArtReflection.html";
                workbook.Save(htmlPath, htmlOptions);

                Console.WriteLine($"HTML file saved successfully to '{htmlPath}'.");
                Console.WriteLine("Open the file in a browser to verify that:");
                Console.WriteLine("- The WordArt displays a left‑to‑right red‑to‑blue gradient.");
                Console.WriteLine("- A reflection effect is visible beneath the WordArt.");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}