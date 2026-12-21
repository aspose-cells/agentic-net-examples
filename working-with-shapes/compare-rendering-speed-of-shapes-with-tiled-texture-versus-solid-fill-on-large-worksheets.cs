// Title: Measure and compare shape rendering speed for tiled texture fill versus solid fill in large Excel worksheets using Aspose.Cells for .NET
// Common Searches: how to benchmark shape fill rendering time with Aspose.Cells in C# | compare save performance of tiled texture fill and solid fill shapes in a large Excel file using Aspose.Cells | measure Aspose.Cells shape rendering speed for texture versus solid fill on .NET | C# example for timing workbook save with many shapes and different fill types in Aspose.Cells | performance testing of Aspose.Cells shape FillType.Texture vs FillType.Solid in large worksheets
// Tags: shape fill type performance Aspose.Cells | benchmark workbook save time with shapes .NET | tiled texture fill shape Aspose.Cells | solid fill shape Aspose.Cells | large worksheet shape rendering Aspose.Cells | Aspose.Cells shape FillType comparison

using System;
using System.IO;
using System.Diagnostics;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeRenderSpeedComparison
{
    // The sample creates two workbooks, each containing 200 rectangle shapes arranged on a grid. One workbook applies a tiled texture fill (using a generated PNG and setting IsTiling=true) while the other uses a solid fill color. Stopwatch measures the time required to save each workbook to XLSX, outputting elapsed milliseconds for both texture‑tiled and solid‑fill workbooks. The code demonstrates generating texture bytes, configuring Shape.Fill properties, and evaluating rendering performance of different FillType values in Aspose.Cells for .NET.
    class Program
    {
        // Number of shapes to add for each test
        private const int ShapeCount = 200;

        // Size of each shape (in pixels)
        private const int ShapeHeight = 30;
        private const int ShapeWidth = 30;

        // Starting cell for shapes
        private const int StartRow = 1;
        private const int StartColumn = 1;

        static void Main(string[] args)
        {
            try
            {
                // License handling (if you have a license file, uncomment and set the correct path)
                // var license = new License();
                // license.SetLicense("Aspose.Cells.lic");

                Console.WriteLine("=== Aspose.Cells Shape Rendering Speed Comparison ===");
                Console.WriteLine($"Adding {ShapeCount} shapes to each workbook...");

                // -------------------------------------------------
                // 1. Shapes with tiled texture fill
                // -------------------------------------------------
                var textureWorkbook = CreateWorkbookWithTextureFill(isTiling: true);
                var textureSavePath = Path.Combine(Directory.GetCurrentDirectory(), "TextureTiledShapes.xlsx");

                var swTexture = Stopwatch.StartNew();
                try
                {
                    textureWorkbook.Save(textureSavePath, SaveFormat.Xlsx);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error saving texture workbook: {ex.Message}");
                }
                swTexture.Stop();

                Console.WriteLine($"Texture (tiled) workbook saved in {swTexture.ElapsedMilliseconds} ms to \"{textureSavePath}\"");

                // -------------------------------------------------
                // 2. Shapes with solid fill
                // -------------------------------------------------
                var solidWorkbook = CreateWorkbookWithSolidFill();
                var solidSavePath = Path.Combine(Directory.GetCurrentDirectory(), "SolidFillShapes.xlsx");

                var swSolid = Stopwatch.StartNew();
                try
                {
                    solidWorkbook.Save(solidSavePath, SaveFormat.Xlsx);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error saving solid workbook: {ex.Message}");
                }
                swSolid.Stop();

                Console.WriteLine($"Solid fill workbook saved in {swSolid.ElapsedMilliseconds} ms to \"{solidSavePath}\"");

                // -------------------------------------------------
                // Summary
                // -------------------------------------------------
                Console.WriteLine();
                Console.WriteLine("=== Summary ===");
                Console.WriteLine($"Tiled texture fill save time : {swTexture.ElapsedMilliseconds} ms");
                Console.WriteLine($"Solid fill save time         : {swSolid.ElapsedMilliseconds} ms");
                Console.WriteLine("Press any key to exit...");
                Console.ReadKey();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }

        /// <param name="isTiling">If true, the texture will be tiled; otherwise it will be stretched.</param>
        /// <returns>Prepared Workbook instance.</returns>
        private static Workbook CreateWorkbookWithTextureFill(bool isTiling)
        {
            // Create a new workbook and get the first worksheet
            var workbook = new Workbook();
            var worksheet = workbook.Worksheets[0];

            // Generate a small PNG byte array to use as custom texture
            byte[] textureBytes = GenerateSampleTextureBytes();

            // Add shapes in a grid layout
            for (int i = 0; i < ShapeCount; i++)
            {
                int row = StartRow + (i / 20) * 2;          // 20 shapes per row, leave a row gap
                int column = StartColumn + (i % 20) * 2;    // 2 columns per shape to give spacing

                // Add a rectangle shape
                Shape shape = worksheet.Shapes.AddRectangle(row, 0, column, 0, ShapeHeight, ShapeWidth);

                // Configure texture fill
                shape.Fill.FillType = FillType.Texture;
                TextureFill texFill = shape.Fill.TextureFill;

                // Use a built‑in texture type for simplicity
                texFill.Type = TextureType.BlueTissuePaper;

                // Apply custom image data (overrides built‑in type if set)
                texFill.ImageData = textureBytes;

                // Set tiling option
                texFill.IsTiling = isTiling;

                // Optional: adjust scaling so the texture is visible
                texFill.Scale = 0.5;
            }

            return workbook;
        }

        /// <returns>Prepared Workbook instance.</returns>
        private static Workbook CreateWorkbookWithSolidFill()
        {
            var workbook = new Workbook();
            var worksheet = workbook.Worksheets[0];

            // Add shapes in a grid layout
            for (int i = 0; i < ShapeCount; i++)
            {
                int row = StartRow + (i / 20) * 2;
                int column = StartColumn + (i % 20) * 2;

                Shape shape = worksheet.Shapes.AddRectangle(row, 0, column, 0, ShapeHeight, ShapeWidth);

                // Configure solid fill
                shape.Fill.FillType = FillType.Solid;
                shape.Fill.SolidFill.Color = Color.FromArgb(255, 70, 130, 180); // SteelBlue
            }

            return workbook;
        }

        /// <returns>Byte array containing PNG image data.</returns>
        private static byte[] GenerateSampleTextureBytes()
        {
            // This is a minimal 8x8 PNG (checkerboard) encoded in Base64.
            const string base64Png =
                "iVBORw0KGgoAAAANSUhEUgAAAAgAAAAICAYAAADED76LAAAAFklEQVQoU2NkYGBg+M+ABYwMDAwA" +
                "AABJRU5ErkJggg==";
            return Convert.FromBase64String(base64Png);
        }
    }
}
