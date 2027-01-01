// Title: C# unit test that confirms TextureFill.IsTiling is set and persisted for a rectangle shape using Aspose.Cells
// Common Searches: how to write a unit test for texture tiling in Aspose.Cells C# | verify TextureFill.IsTiling remains true after saving an Excel workbook with Aspose.Cells | Aspose.Cells example of shape rectangle texture fill with TilePicOption scaling | unit testing shape Fill.TextureFill.IsTiling property in .NET | check persistence of texture fill tiling settings after workbook reload in Aspose.Cells
// Tags: Aspose.Cells texture fill tiling unit test | C# shape texture fill IsTiling verification | built‑in texture type BlueTissuePaper usage | TilePicOption scale and offset example | persist texture fill settings after workbook save | rectangle shape texture fill with Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsTextureTilingTest
{
    // The example defines a C# unit test that creates a workbook, adds a rectangle shape, sets its Fill.FillType to Texture, applies a built‑in texture (BlueTissuePaper) with IsTiling enabled, configures TilePicOption for visual effect, asserts the IsTiling flag, saves the workbook, reloads it, and asserts that the tiling setting persists.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                TextureFillTests.TestIsTilingTrue();
                Console.WriteLine("All tests passed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Test failed: {ex.Message}");
                Environment.Exit(1);
            }
        }
    }

    public static class TextureFillTests
    {
        public static void TestIsTilingTrue()
        {
            // Arrange: create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Act: add a rectangle shape and configure its texture fill
            // The shape coordinates are (upperRow, upperColumn, lowerRow, lowerColumn, width, height)
            Shape rectangle = worksheet.Shapes.AddRectangle(1, 0, 1, 0, 150, 300);
            rectangle.Fill.FillType = FillType.Texture;                     // Enable texture fill
            TextureFill textureFill = rectangle.Fill.TextureFill;           // Get the TextureFill object

            // Use a built‑in texture type – no external image file required
            textureFill.Type = TextureType.BlueTissuePaper;

            // Enable tiling
            textureFill.IsTiling = true;

            // Optional: configure a TilePicOption to make the tiling effect visible
            TilePicOption tileOption = new TilePicOption
            {
                ScaleX = 0.5,
                ScaleY = 0.5,
                OffsetX = 5,
                OffsetY = 5
            };
            textureFill.TilePicOption = tileOption;

            // Assert: the IsTiling property must be true
            AssertTrue(textureFill.IsTiling, "TextureFill.IsTiling should be true after setting it.");

            // Save the workbook so that the visual result can be examined manually
            const string outputPath = "TextureFillTilingDemo.xlsx";
            workbook.Save(outputPath);

            // Verify that the file was created
            if (!System.IO.File.Exists(outputPath))
            {
                throw new Exception($"Failed to create output file '{outputPath}'.");
            }

            // Additional sanity check: reload the workbook and verify the property persists
            Workbook reloaded = new Workbook(outputPath);
            Shape reloadedShape = reloaded.Worksheets[0].Shapes[0];
            bool reloadedIsTiling = reloadedShape.Fill.TextureFill.IsTiling;
            AssertTrue(reloadedIsTiling, "TextureFill.IsTiling should remain true after saving and reloading.");
        }

        /// <summary>
        /// Simple assertion helper that throws an exception when the condition is false.
        /// </summary>
        private static void AssertTrue(bool condition, string message)
        {
            if (!condition)
            {
                throw new Exception($"Assertion failed: {message}");
            }
        }
    }
}
