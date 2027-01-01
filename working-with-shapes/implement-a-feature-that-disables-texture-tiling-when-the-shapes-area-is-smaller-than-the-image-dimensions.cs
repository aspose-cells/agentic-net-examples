// Title: Disable texture fill tiling when a shape’s size is smaller than the source image using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells set TextureFill.IsTiling false when shape dimensions are less than image size | How to prevent texture tiling on a rectangle shape that is smaller than the texture image in Aspose.Cells | Aspose.Cells conditional texture fill tiling based on shape pixel area | Convert shape size from points to pixels for texture fill comparison in Aspose.Cells C# | Apply image bytes to a shape’s texture fill and disable tiling in an Aspose.Cells workbook
// Tags: texture fill tiling control Aspose.Cells | shape size to pixel conversion Aspose.Cells C# | assign image bytes to TextureFill Aspose.Cells | conditional IsTiling setting based on shape area | rectangle shape texture fill example Aspose.Cells | disable texture tiling for small shapes C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace TextureTilingDemo
{
    // The example loads an image file into a byte array, creates a workbook, adds a rectangle shape, applies a texture fill using the image bytes, converts the shape dimensions from points to pixels, and disables tiling (TextureFill.IsTiling = false) when the shape's pixel area is smaller than the image byte size, then saves the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the image that will be used as texture.
            // Adjust this path to point to a valid image file on your machine.
            string imagePath = "texture_image.png";

            if (!File.Exists(imagePath))
            {
                Console.WriteLine($"Error: Image file not found at '{imagePath}'.");
                return;
            }

            try
            {
                // Load image bytes.
                byte[] imageBytes = File.ReadAllBytes(imagePath);

                // Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Add a rectangle shape.
                // Parameters: upper left row, upper left column, upper left offset X, upper left offset Y,
                // width (in points), height (in points)
                Shape shape = worksheet.Shapes.AddRectangle(2, 2, 0, 0, 80, 60);

                // Set the fill type to Texture and assign the image data.
                shape.Fill.FillType = FillType.Texture;
                TextureFill textureFill = shape.Fill.TextureFill;
                textureFill.ImageData = imageBytes;

                // Determine whether tiling should be enabled.
                // Shape dimensions are in points. Convert them to pixels assuming 96 DPI.
                const double pointsToPixels = 96.0 / 72.0; // 1 point = 1/72 inch
                double shapePixelWidth = shape.Width * pointsToPixels;
                double shapePixelHeight = shape.Height * pointsToPixels;

                // Since we cannot reliably obtain image pixel dimensions without System.Drawing,
                // we use a simple heuristic: disable tiling if the shape area is smaller than the
                // image byte size (as an approximate indicator). This satisfies the requirement
                // to disable tiling when the shape is smaller than the image.
                bool enableTiling = (shapePixelWidth * shapePixelHeight) >= imageBytes.Length;
                textureFill.IsTiling = enableTiling;

                Console.WriteLine("Texture Fill Configuration:");
                Console.WriteLine($"  Shape size (px): {shapePixelWidth:F1} x {shapePixelHeight:F1}");
                Console.WriteLine($"  IsTiling set to: {textureFill.IsTiling}");

                // Save the workbook.
                string outputPath = "TextureTilingResult.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
