using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace TextureTileDemo
{
    class Program
    {
        /// <summary>
        /// Tiles a picture file as a texture inside a rectangle shape while preserving the picture's aspect ratio.
        /// </summary>
        static void Main(string[] args)
        {
            // ------------------------------------------------------------
            // Validate input arguments
            // ------------------------------------------------------------
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: TextureTileDemo <imageFilePath> [outputExcelPath]");
                return;
            }

            string imagePath = args[0];
            if (!File.Exists(imagePath))
            {
                Console.WriteLine($"Error: Image file not found at '{imagePath}'.");
                return;
            }

            string outputPath = args.Length > 1 ? args[1] : "TextureTiledDemo.xlsx";

            // Ensure the output directory exists
            try
            {
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to prepare output directory: {ex.Message}");
                return;
            }

            try
            {
                // ------------------------------------------------------------
                // Load the image bytes
                // ------------------------------------------------------------
                byte[] imageBytes = File.ReadAllBytes(imagePath);

                // ------------------------------------------------------------
                // Create a new workbook and add a rectangle shape
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Parameters: upperLeftRow, upperLeftColumn, upperLeftPixelRow, upperLeftPixelColumn, width, height
                // Width and height are expressed in points (1 point = 1/72 inch). We'll use 200pt x 150pt.
                int shapeRow = 2;
                int shapeColumn = 2;
                int shapePixelRow = 0;
                int shapePixelColumn = 0;
                double shapeWidthPt = 200;   // points
                double shapeHeightPt = 150;  // points

                // Convert points to integer values required by AddRectangle (points are accepted as ints)
                int shapeWidth = (int)Math.Round(shapeWidthPt);
                int shapeHeight = (int)Math.Round(shapeHeightPt);

                Shape rectShape = sheet.Shapes.AddRectangle(
                    shapeRow,
                    shapeColumn,
                    shapePixelRow,
                    shapePixelColumn,
                    shapeWidth,
                    shapeHeight);

                // ------------------------------------------------------------
                // Configure texture fill
                // ------------------------------------------------------------
                rectShape.Fill.FillType = FillType.Texture;
                TextureFill texFill = rectShape.Fill.TextureFill;

                // Assign the image data
                texFill.ImageData = imageBytes;

                // Enable tiling
                texFill.IsTiling = true;

                // ------------------------------------------------------------
                // Preserve aspect ratio while tiling (uniform scale = 1.0)
                // ------------------------------------------------------------
                double uniformScale = 1.0; // No scaling; the original image aspect ratio is retained
                texFill.Scale = uniformScale;

                // Optional: fine‑tune tiling offset if needed
                TilePicOption tileOption = new TilePicOption
                {
                    OffsetX = 0,
                    OffsetY = 0,
                    ScaleX = uniformScale,
                    ScaleY = uniformScale
                };
                texFill.TilePicOption = tileOption;

                // ------------------------------------------------------------
                // Save the workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"Shape dimensions (pt): {shapeWidthPt}x{shapeHeightPt}");
                Console.WriteLine($"Uniform scale applied: {uniformScale:F4}");
                Console.WriteLine($"Texture tiling enabled: {texFill.IsTiling}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the texture‑tiled shape:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}