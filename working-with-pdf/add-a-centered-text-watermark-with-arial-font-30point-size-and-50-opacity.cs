// Title: Create a centered Arial 30‑point text watermark with 50% opacity in an Excel workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# add centered text watermark to Excel worksheet | how to set watermark transparency to 50% with Aspose.Cells .NET | create Arial font watermark behind cells using Aspose.Cells | center a WordArt shape as watermark in Excel with Aspose.Cells C# | add CONFIDENTIAL text watermark to generated workbook using Aspose.Cells
// Tags: Aspose.Cells API add watermark shape | configure watermark opacity Aspose.Cells | Arial font WordArt watermark Excel | background placement of shape Aspose.Cells | center shape within used range Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using System.Drawing;

namespace AsposeCellsWatermarkDemo
{
    // The example loads an existing workbook or creates a new one, then inserts a WordArt shape containing the text "CONFIDENTIAL" with Arial 30‑point font, 50% transparency, and gray color. It computes the used range, positions the shape at the sheet's center, sets the shape to free‑floating placement so it appears behind the cells, and saves the workbook as "output_with_watermark.xlsx".
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input workbook (if you have one). If the file does not exist, a new workbook will be created.
            string inputPath = "input.xlsx";
            string outputPath = "output_with_watermark.xlsx";

            Workbook workbook = null;

            try
            {
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading existing workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine("Input file not found. Creating a new workbook.");
                    workbook = new Workbook();
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load or create workbook: {ex.Message}");
                return;
            }

            // Work with the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Define watermark text and appearance
            const string watermarkText = "CONFIDENTIAL";
            const string fontName = "Arial";
            const int fontSize = 30;               // 30‑point size
            const double opacity = 0.5;            // 50% opacity (Transparency = 0.5)

            // Add a WordArt shape that will serve as the watermark.
            // Parameters: effect, text, fontName, size, bold, italic,
            // topRow, top (pixel offset), leftColumn, left (pixel offset), height, width
            Shape watermark = worksheet.Shapes.AddTextEffect(
                MsoPresetTextEffect.TextEffect1,   // any preset effect works for a plain text watermark
                watermarkText,
                fontName,
                fontSize,
                false,    // not bold
                false,    // not italic
                0,        // top row index
                0,        // top pixel offset
                0,        // left column index
                0,        // left pixel offset
                200,      // height in pixels
                600);     // width in pixels

            // Center the shape horizontally and vertically within the used range.
            // Calculate the used range dimensions.
            int usedRows = worksheet.Cells.MaxDataRow + 1;
            int usedColumns = worksheet.Cells.MaxDataColumn + 1;

            // Approximate row height and column width in pixels.
            // These approximations are sufficient for a demo; for production you may query actual pixel sizes.
            const double defaultRowHeight = 15.0;   // points (approx 20 pixels)
            const double defaultColumnWidth = 64.0; // pixels (default column width)

            double sheetHeight = usedRows * defaultRowHeight;
            double sheetWidth = usedColumns * defaultColumnWidth;

            // Position the watermark at the center of the sheet.
            watermark.Top = (int)((sheetHeight - watermark.Height) / 2);
            watermark.Left = (int)((sheetWidth - watermark.Width) / 2);

            // Set the shape's fill transparency to achieve 50% opacity.
            watermark.Fill.Transparency = opacity; // 0.0 = opaque, 1.0 = fully transparent

            // Optional: give the watermark a light gray color so it does not obscure data.
            watermark.Font.Color = Color.Gray;

            // Ensure the watermark is placed behind the cells.
            // The ZOrder property is not directly exposed; instead we set the shape's placement to FreeFloating
            // and mark it as a background shape.
            watermark.Placement = PlacementType.FreeFloating;
            watermark.IsLocked = false; // allow it to be moved if needed

            // Save the workbook with the watermark.
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully with watermark at \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}
