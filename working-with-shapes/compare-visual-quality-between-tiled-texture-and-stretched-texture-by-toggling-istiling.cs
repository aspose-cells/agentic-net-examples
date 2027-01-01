// Title: How to compare tiled and stretched texture fills on rectangle shapes using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set IsTiling true for texture fill on a shape | C# example of tiling versus stretching an image fill in Excel using Aspose.Cells | How to add rectangle shape with texture fill and control tiling in Aspose.Cells | Visual comparison of tiled and stretched texture fills in an Excel workbook with Aspose.Cells | Create texture fill for shape from a byte array in Aspose.Cells .NET
// Tags: Aspose.Cells texture fill tiling | C# rectangle shape with image fill | IsTiling property usage Aspose.Cells | Excel workbook shape texture from byte array | tiled vs stretched texture comparison Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace TextureComparisonDemo
{
    // The sample creates a workbook, adds two rectangle shapes, and applies the same PNG image as a texture fill. One shape uses IsTiling = true to tile the image, the other uses IsTiling = false to stretch it. Text boxes label each shape, and the workbook is saved as TextureComparison.xlsx for visual side‑by‑side comparison.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare a small PNG image as a byte array.
                //    Using a Base64 string avoids external file dependencies.
                // -----------------------------------------------------------------
                const string base64Png =
                    "iVBORw0KGgoAAAANSUhEUgAAABAAAAAQCAQAAAC1+jfqAAAAKklEQVR4AWP8//8/AyWg" +
                    "gJGBgYGB4T8YGBgYGBgYGBgYGBgYGBgYGBgYGBgYGBgYGBgYGBgYGBgYGBgYGBgYGBgY" +
                    "GAAABJRU5ErkJggg=="; // 16x16 red square

                byte[] textureData = Convert.FromBase64String(base64Png);

                // -----------------------------------------------------------------
                // 2. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "TextureComparison";

                // -----------------------------------------------------------------
                // 3. Add the first rectangle shape – tiled texture.
                // -----------------------------------------------------------------
                // Parameters: upperLeftRow, upperLeftColumn, upperLeftRowOffsetPixels,
                // upperLeftColumnOffsetPixels, widthPixels, heightPixels
                Shape tiledShape = sheet.Shapes.AddRectangle(2, 1, 0, 0, 300, 200);
                tiledShape.Name = "TiledTextureShape";

                // Configure texture fill
                tiledShape.Fill.FillType = FillType.Texture;
                TextureFill tiledFill = tiledShape.Fill.TextureFill;
                tiledFill.ImageData = textureData;          // Use the same image data
                tiledFill.IsTiling = true;                 // Tile the picture
                tiledFill.Transparency = 0.0;              // Fully opaque

                // Optional: adjust tile scaling/offset to make the tiling visible
                tiledFill.TilePicOption = new TilePicOption
                {
                    ScaleX = 50,   // 50% of original size
                    ScaleY = 50,
                    OffsetX = 5,
                    OffsetY = 5
                };

                // -----------------------------------------------------------------
                // 4. Add the second rectangle shape – stretched texture.
                // -----------------------------------------------------------------
                Shape stretchedShape = sheet.Shapes.AddRectangle(2, 6, 0, 0, 300, 200);
                stretchedShape.Name = "StretchedTextureShape";

                // Configure texture fill
                stretchedShape.Fill.FillType = FillType.Texture;
                TextureFill stretchedFill = stretchedShape.Fill.TextureFill;
                stretchedFill.ImageData = textureData;      // Same image data
                stretchedFill.IsTiling = false;            // Stretch the picture
                stretchedFill.Transparency = 0.0;          // Fully opaque

                // -----------------------------------------------------------------
                // 5. Add descriptive text boxes above each shape.
                // -----------------------------------------------------------------
                AddLabel(sheet, "Tiled (IsTiling = true)", 1, 1);
                AddLabel(sheet, "Stretched (IsTiling = false)", 1, 6);

                // -----------------------------------------------------------------
                // 6. Save the workbook.
                // -----------------------------------------------------------------
                const string outputPath = "TextureComparison.xlsx";

                // Ensure the directory exists (handles cases where a path is provided)
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{Path.GetFullPath(outputPath)}'.");
                Console.WriteLine("Open the file to visually compare the tiled vs. stretched texture.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while creating the texture comparison workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        private static void AddLabel(Worksheet sheet, string text, int row, int column)
        {
            try
            {
                // Add a textbox shape
                Shape label = sheet.Shapes.AddTextBox(row, column, 0, 0, 300, 30);
                label.Text = text;
                label.Font.Size = 12;
                label.Font.IsBold = true;

                // Set solid fill for the label background
                label.Fill.FillType = FillType.Solid;
                // Note: SolidColor property may not be available in some versions; default color is used.

                // Light border
                label.Line.Weight = 0.5;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to add label '{text}': {ex.Message}");
            }
        }
    }
}
