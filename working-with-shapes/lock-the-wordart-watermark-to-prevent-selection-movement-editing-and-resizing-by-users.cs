using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace WordArtWatermarkLockDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Get the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Add a WordArt shape that will act as a watermark
                // Parameters: style, text, topRow, top (pixels), leftColumn, left (pixels), height (pixels), width (pixels)
                Shape watermark = worksheet.Shapes.AddWordArt(
                    PresetWordArtStyle.WordArtStyle1,
                    "CONFIDENTIAL",
                    0,          // top row
                    0,          // top offset in pixels
                    0,          // left column
                    0,          // left offset in pixels
                    200,        // height
                    600);       // width

                // Make the watermark semi‑transparent and remove its outline
                watermark.Fill.Transparency = 0.5;          // 50% transparent
                watermark.HasLine = false;                 // no border
                watermark.RotationAngle = -45;             // diagonal appearance (degrees)

                // Lock the shape so that users cannot select, move, edit or resize it
                watermark.SetLockedProperty(ShapeLockType.Selection, true);      // lock selection
                watermark.SetLockedProperty(ShapeLockType.Move, true);           // lock movement
                watermark.SetLockedProperty(ShapeLockType.Resize, true);         // lock resizing
                watermark.SetLockedProperty(ShapeLockType.AdjustHandles, true); // lock adjustment handles

                // Protect the worksheet to enforce the locked settings
                worksheet.Protect(ProtectionType.All);

                // Save the workbook
                string outputPath = "WordArtWatermarkLocked.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The WordArt watermark is locked against selection, movement, editing, and resizing.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}