using System;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace TextureTilingPerformance
{
    class Program
    {
        // Number of shapes to add – adjust for your test machine.
        private const int ShapeCount = 2000;

        // Path to a texture image that will be used for the fill.
        // Place a PNG/JPG file named "texture.png" in the same folder as the executable.
        private static readonly string TextureImagePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "texture.png");

        static void Main(string[] args)
        {
            // Verify that the texture image exists.
            if (!File.Exists(TextureImagePath))
            {
                Console.WriteLine($"Texture image not found at \"{TextureImagePath}\".");
                Console.WriteLine("Please copy a PNG/JPG file named \"texture.png\" to the executable directory and rerun.");
                return;
            }

            // Load the image bytes once – reuse for all shapes.
            byte[] textureBytes = File.ReadAllBytes(TextureImagePath);

            Console.WriteLine("=== Texture Tiling Performance Test ===");
            Console.WriteLine($"Number of shapes per workbook: {ShapeCount}");
            Console.WriteLine($"Texture image size: {textureBytes.Length} bytes");
            Console.WriteLine();

            // Test without tiling
            Console.WriteLine("Running test WITHOUT tiling...");
            RunTest(textureBytes, enableTiling: false);

            Console.WriteLine();

            // Test with tiling
            Console.WriteLine("Running test WITH tiling...");
            RunTest(textureBytes, enableTiling: true);

            Console.WriteLine();
            Console.WriteLine("Test completed. Press any key to exit.");
            Console.ReadKey();
        }

        /// <summary>
        /// Creates a workbook, adds a large number of rectangle shapes,
        /// applies a texture fill (tiling enabled/disabled) and measures
        /// the time spent on shape creation, fill configuration and saving.
        /// </summary>
        /// <param name="textureData">Byte array of the texture image.</param>
        /// <param name="enableTiling">True to set TextureFill.IsTiling = true.</param>
        private static void RunTest(byte[] textureData, bool enableTiling)
        {
            // Stopwatch for the whole operation
            Stopwatch totalStopwatch = Stopwatch.StartNew();

            // 1. Create workbook and get first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // 2. Prepare a stopwatch for shape creation & fill configuration
            Stopwatch shapeStopwatch = Stopwatch.StartNew();

            // Random generator for shape positions (to avoid overlapping too much)
            Random rnd = new Random(0);

            for (int i = 0; i < ShapeCount; i++)
            {
                // Random top-left cell and offset within the cell
                int row = rnd.Next(0, 100);
                int column = rnd.Next(0, 20);
                int offsetX = rnd.Next(0, 5);
                int offsetY = rnd.Next(0, 5);
                int width = rnd.Next(30, 120);
                int height = rnd.Next(30, 120);

                // Add a rectangle shape
                Shape shape = sheet.Shapes.AddRectangle(row, column, offsetX, offsetY, width, height);

                // Set fill type to texture
                shape.Fill.FillType = FillType.Texture;

                // Configure texture fill
                TextureFill texFill = shape.Fill.TextureFill;
                texFill.ImageData = textureData;
                texFill.IsTiling = enableTiling;

                // Optional: set a modest scale so the texture is visible
                texFill.Scale = 0.8;

                // If tiling is enabled, we can also tweak TilePicOption to simulate realistic usage
                if (enableTiling)
                {
                    TilePicOption tileOption = new TilePicOption
                    {
                        ScaleX = 50, // 50% of original width
                        ScaleY = 50, // 50% of original height
                        OffsetX = 5,
                        OffsetY = 5
                    };
                    texFill.TilePicOption = tileOption;
                }
            }

            shapeStopwatch.Stop();
            Console.WriteLine($"Shape creation & texture fill configuration time: {shapeStopwatch.ElapsedMilliseconds} ms");

            // 3. Measure saving time
            Stopwatch saveStopwatch = Stopwatch.StartNew();

            string fileName = enableTiling
                ? $"Workbook_TilingOn_{ShapeCount}shapes.xlsx"
                : $"Workbook_TilingOff_{ShapeCount}shapes.xlsx";

            try
            {
                workbook.Save(fileName, SaveFormat.Xlsx);
                saveStopwatch.Stop();
                Console.WriteLine($"Workbook saved as \"{fileName}\" in {saveStopwatch.ElapsedMilliseconds} ms");
            }
            catch (Exception ex)
            {
                saveStopwatch.Stop();
                Console.WriteLine($"Error saving workbook: {ex.Message}");
            }

            totalStopwatch.Stop();
            Console.WriteLine($"Total elapsed time (creation + save): {totalStopwatch.ElapsedMilliseconds} ms");
        }
    }
}