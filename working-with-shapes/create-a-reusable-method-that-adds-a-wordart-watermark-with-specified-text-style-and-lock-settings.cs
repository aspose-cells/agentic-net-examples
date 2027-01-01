// Title: Add a reusable WordArt watermark with custom text, style, opacity and lock settings to an Excel worksheet using Aspose.Cells for .NET
// Common Searches: how to insert a WordArt watermark with opacity in Aspose.Cells C# | Aspose.Cells C# method to add WordArt shape and lock its adjust handles | set selection lock on WordArt shape in a protected worksheet using Aspose.Cells | reuse WordArt watermark function across multiple worksheets Aspose.Cells .NET | apply rotated LightGray WordArt watermark to an Excel file with Aspose.Cells
// Tags: add WordArt shape Aspose.Cells | configure WordArt opacity Aspose.Cells | lock WordArt adjust handles Aspose.Cells | protect worksheet lock WordArt selection Aspose.Cells | rotate WordArt watermark Aspose.Cells | save workbook with WordArt watermark Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsWordArtWatermark
{
    // Defines a static AddWordArtWatermark method that creates a WordArt shape, sets its fill color, transparency, rotation, and lock properties, then returns the Shape. The sample program creates a workbook, adds sample data, calls the method with custom text and style, protects the sheet to enforce the locks, and saves the file as WordArtWatermark.xlsx.
    class Program
    {
        /// <param name="worksheet">Target worksheet.</param>
        /// <param name="text">Watermark text.</param>
        /// <param name="style">Preset WordArt style.</param>
        /// <param name="lockAdjustHandles">If true, the shape's adjust handles are locked.</param>
        /// <param name="lockSelection">If true, the shape cannot be selected when the sheet is protected.</param>
        /// <param name="opacity">Opacity of the watermark (0.0 = fully transparent, 1.0 = fully opaque).</param>
        /// <returns>The created Shape object.</returns>
        static Shape AddWordArtWatermark(Worksheet worksheet, string text, PresetWordArtStyle style,
                                         bool lockAdjustHandles, bool lockSelection, double opacity = 0.5)
        {
            // Define a size that roughly covers the printable area.
            const int topRow = 0;
            const int leftColumn = 0;
            const int topOffset = 0;   // vertical offset in pixels
            const int leftOffset = 0;  // horizontal offset in pixels
            const int width = 800;     // adjust as needed for your page size
            const int height = 600;    // adjust as needed for your page size

            // Add the WordArt shape.
            Shape wordArt = worksheet.Shapes.AddWordArt(
                style,
                text,
                topRow,
                topOffset,
                leftColumn,
                leftOffset,
                height,
                width);

            // Configure appearance to act as a watermark.
            wordArt.Fill.FillType = FillType.Solid;
            wordArt.Fill.SolidFill.Color = Color.LightGray;
            wordArt.Fill.Transparency = opacity; // 0 = opaque, 1 = fully transparent
            wordArt.HasLine = false;              // hide outline
            wordArt.RotationAngle = -45;           // rotate for visual effect

            // Apply lock settings.
            wordArt.SetLockedProperty(ShapeLockType.AdjustHandles, lockAdjustHandles);
            wordArt.SetLockedProperty(ShapeLockType.Selection, lockSelection);

            return wordArt;
        }

        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Sample data to demonstrate watermark positioning.
                sheet.Cells["A1"].PutValue("Sample Data");
                sheet.Cells["B2"].PutValue(12345);
                sheet.Cells["C3"].PutValue(DateTime.Now);

                // Add the WordArt watermark.
                AddWordArtWatermark(
                    worksheet: sheet,
                    text: "CONFIDENTIAL",
                    style: PresetWordArtStyle.WordArtStyle1,
                    lockAdjustHandles: true,
                    lockSelection: true,
                    opacity: 0.7);

                // Protect the worksheet to enforce lock settings.
                sheet.Protect(ProtectionType.All);

                // Save the workbook.
                string outputPath = "WordArtWatermark.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
