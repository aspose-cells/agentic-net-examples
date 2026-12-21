// Title: Determine whether a Shape is a locked WordArt watermark using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells check if WordArt shape is locked as a watermark | How to use GetLockedProperty with ShapeLockType.Selection in Aspose.Cells | Identify locked WordArt watermark shapes in an Excel worksheet programmatically | Aspose.Cells shape.IsWordArt validation example | Protect worksheet and verify WordArt watermark lock status with C#
// Tags: Aspose.Cells GetLockedProperty ShapeLockType.Selection | WordArt watermark lock detection Aspose.Cells | shape.IsWordArt validation C# | worksheet protection shape lock Aspose.Cells | locked WordArt shape identification .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace LockedWordArtWatermarkDemo
{
    // The example defines an IsLockedWordArtWatermark function that returns true only when a non‑null shape is a WordArt object and its Selection lock property is enabled via GetLockedProperty. It demonstrates creating a workbook, adding a formatted WordArt shape as a watermark, locking its selection, protecting the worksheet, invoking the function to confirm the lock status, and saving the file.
    class Program
    {
        /// <param name="shape">The shape to evaluate.</param>
        /// <returns>True if the shape is WordArt and its Selection lock is enabled; otherwise false.</returns>
        static bool IsLockedWordArtWatermark(Shape shape)
        {
            if (shape == null)
                return false;

            // Verify the shape is a WordArt object.
            if (!shape.IsWordArt)
                return false;

            // Check the lock type that prevents selection when the worksheet is protected.
            // ShapeLockType.Selection is the most appropriate for a "locked" watermark.
            try
            {
                return shape.GetLockedProperty(ShapeLockType.Selection);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while checking lock property: {ex.Message}");
                return false;
            }
        }

        static void Main(string[] args)
        {
            // Initialize a new workbook.
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Add a WordArt shape that will act as a watermark.
            // Parameters: style, text, topRow, top, leftColumn, left, height, width
            Shape wordArt = worksheet.Shapes.AddWordArt(
                PresetWordArtStyle.WordArtStyle1,
                "CONFIDENTIAL",
                5,   // topRow
                0,   // top offset (pixels)
                2,   // leftColumn
                0,   // left offset (pixels)
                100, // height (pixels)
                400  // width (pixels)
            );

            // Apply typical watermark formatting (light gray, semi‑transparent).
            wordArt.Fill.FillType = FillType.Solid;
            wordArt.Fill.SolidFill.Color = System.Drawing.Color.LightGray;
            wordArt.Fill.Transparency = 0.7; // 70% transparent

            // Lock the shape so it cannot be selected when the sheet is protected.
            // ShapeLockType.Selection controls whether the shape can be selected.
            wordArt.SetLockedProperty(ShapeLockType.Selection, true);

            // Protect the worksheet to enforce the lock (optional for demonstration).
            worksheet.Protect(ProtectionType.All);

            // Use the custom function to verify the shape status.
            bool isLockedWatermark = IsLockedWordArtWatermark(wordArt);
            Console.WriteLine($"Is the shape a locked WordArt watermark? {isLockedWatermark}");

            // Save the workbook to verify the result manually if needed.
            string outputPath = "LockedWordArtWatermarkDemo.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to: {outputPath}");
        }
    }
}
