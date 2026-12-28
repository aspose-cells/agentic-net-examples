using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace AsposeCellsBitmapExample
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
                // 2. Add a rectangle shape to the worksheet.
                //    Parameters: upper left row, upper left column, top offset (pixels),
                //    left offset (pixels), height (pixels), width (pixels)
                // -----------------------------------------------------------------
                // Row and column indices are zero‑based.
                Shape rect = sheet.Shapes.AddRectangle(
                    2,   // upperLeftRow
                    1,   // upperLeftColumn
                    20,  // top (pixels)
                    20,  // left (pixels)
                    150, // height (pixels)
                    300  // width (pixels)
                );

                // -----------------------------------------------------------------
                // 3. Fill the shape using Aspose.Cells fill objects (acting as brushes).
                //    We'll demonstrate three different fill types:
                //      a) Solid color fill
                //      b) Two‑color gradient fill
                //      c) Texture fill using an image file
                // -----------------------------------------------------------------

                // ---- a) Solid color fill (equivalent to a solid brush) ----
                rect.Fill.FillType = FillType.Solid;
                rect.Fill.SolidFill.Color = Color.FromArgb(255, 70, 130, 180); // SteelBlue

                // ---- b) Two‑color gradient fill (equivalent to a gradient brush) ----
                // Uncomment the following lines to replace the solid fill with a gradient.
                /*
                rect.Fill.FillType = FillType.Gradient;
                // Gradient from LightSkyBlue to White, vertical direction, variant 1
                rect.Fill.SetTwoColorGradient(
                    Color.LightSkyBlue,
                    Color.White,
                    GradientStyleType.Vertical,
                    variant: 1);
                */

                // ---- c) Texture fill (equivalent to a picture brush) ----
                // Uncomment the following block to use an external image as texture.
                /*
                string texturePath = "texture.png"; // Ensure the file exists in the executable folder.
                if (!File.Exists(texturePath))
                {
                    Console.WriteLine($"Texture file not found: {texturePath}");
                }
                else
                {
                    rect.Fill.FillType = FillType.Texture;
                    TextureFill texFill = rect.Fill.TextureFill;
                    texFill.Type = TextureType.Custom; // Use custom image
                    texFill.ImageData = File.ReadAllBytes(texturePath);
                    texFill.IsTiling = true; // Tile the picture across the shape
                }
                */

                // -----------------------------------------------------------------
                // 4. Render the worksheet (which now contains the filled shape) to a bitmap
                //    and export it as a GIF image.
                // -----------------------------------------------------------------
                // Configure rendering options.
                ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                {
                    // Render the whole sheet on a single page.
                    OnePagePerSheet = true,
                    // Optional: increase resolution for better quality.
                    HorizontalResolution = 150,
                    VerticalResolution = 150
                    // No need to set ImageFormat; the format is inferred from the file extension.
                };

                // Create a SheetRender object for the first worksheet.
                SheetRender sheetRender = new SheetRender(sheet, renderOptions);

                // Render the first (and only) page to a GIF file.
                string outputPath = "ShapeFilledOutput.gif";

                try
                {
                    sheetRender.ToImage(0, outputPath);
                    Console.WriteLine($"Bitmap with filled shape successfully saved as GIF: {outputPath}");
                }
                catch (Exception renderEx)
                {
                    Console.WriteLine("Error during rendering:");
                    Console.WriteLine(renderEx.Message);
                }
            }
            catch (Exception ex)
            {
                // Any exception is written to the console – do not hide failures.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}