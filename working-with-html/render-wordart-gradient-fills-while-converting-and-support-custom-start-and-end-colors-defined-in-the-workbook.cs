// Title: Apply custom two‑color gradient fill to WordArt shape and export workbook to PDF and PNG using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set vertical two‑color gradient on WordArt shape | How to read HTML color codes from worksheet cells and use them for WordArt fill in Aspose.Cells | Export worksheet containing gradient WordArt to PDF with Aspose.Cells .NET | Render WordArt with custom start and end colors to PNG using Aspose.Cells | C# parse HTML color string for Aspose.Cells shape fill
// Tags: Aspose.Cells set two‑color gradient fill | WordArt shape gradient fill .NET | parse HTML color string C# | export workbook to PDF Aspose.Cells | render worksheet to PNG Aspose.Cells

using System;
using System.Drawing;
using System.Drawing.Imaging;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace WordArtGradientDemo
{
    // The example creates a new workbook, writes HTML color codes to cells A1 and A2, parses them into System.Drawing.Color values, adds a WordArt shape, applies a vertical two‑color gradient using the parsed start and end colors, sets the fill type to gradient, then saves the workbook as a PDF and renders the worksheet as a PNG image before disposing the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            Workbook workbook = null;
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and obtain the first worksheet.
                // -----------------------------------------------------------------
                workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Demo";

                // -----------------------------------------------------------------
                // 2. Prepare custom start and end colors.
                //    Store them in cells A1 and A2 as HTML color strings.
                // -----------------------------------------------------------------
                sheet.Cells["A1"].PutValue("#FF5733"); // Start color (orange)
                sheet.Cells["A2"].PutValue("#33A1FF"); // End color (blue)

                Color startColor = ParseHtmlColor(sheet.Cells["A1"].StringValue);
                Color endColor   = ParseHtmlColor(sheet.Cells["A2"].StringValue);

                // -----------------------------------------------------------------
                // 3. Add a WordArt shape.
                // -----------------------------------------------------------------
                // Parameters: style, text, upperLeftRow, upperLeftColumn, top, left, height, width
                Shape wordArt = sheet.Shapes.AddWordArt(
                    PresetWordArtStyle.WordArtStyle1,
                    "Gradient WordArt",
                    2,   // upper left row index
                    2,   // upper left column index
                    10,  // top offset (pixels)
                    10,  // left offset (pixels)
                    100, // height (pixels)
                    400  // width (pixels)
                );

                Console.WriteLine($"IsWordArt: {wordArt.IsWordArt}");

                // -----------------------------------------------------------------
                // 4. Apply a two‑color gradient fill to the WordArt.
                // -----------------------------------------------------------------
                wordArt.Fill.SetTwoColorGradient(startColor, endColor, GradientStyleType.Vertical, 1);
                wordArt.Fill.FillType = FillType.Gradient;
                wordArt.Fill.Transparency = 0; // 0 = opaque

                // -----------------------------------------------------------------
                // 5. Save the workbook to PDF and PNG to verify the rendering.
                // -----------------------------------------------------------------
                string pdfPath = "WordArtGradientDemo.pdf";
                string pngPath = "WordArtGradientDemo.png";

                workbook.Save(pdfPath, SaveFormat.Pdf);
                Console.WriteLine($"Workbook saved as PDF: {pdfPath}");

                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    // Default image format is PNG; explicit setting omitted to avoid API mismatch.
                    OnePagePerSheet = true,
                    HorizontalResolution = 200,
                    VerticalResolution = 200
                };

                SheetRender renderer = new SheetRender(sheet, imgOptions);
                renderer.ToImage(0, pngPath);
                Console.WriteLine($"Worksheet rendered as PNG: {pngPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
            finally
            {
                // -----------------------------------------------------------------
                // 6. Clean up.
                // -----------------------------------------------------------------
                workbook?.Dispose();
            }
        }

        /// <param name="htmlColor">HTML color string.</param>
        /// <returns>Corresponding Color.</returns>
        private static Color ParseHtmlColor(string htmlColor)
        {
            if (string.IsNullOrWhiteSpace(htmlColor))
                throw new ArgumentException("Color string cannot be null or empty.");

            string normalized = htmlColor.Trim();
            if (!normalized.StartsWith("#"))
                normalized = "#" + normalized;

            try
            {
                return ColorTranslator.FromHtml(normalized);
            }
            catch (Exception ex)
            {
                throw new FormatException($"Failed to parse color '{htmlColor}'. Ensure it is a valid HTML color code.", ex);
            }
        }
    }
}
