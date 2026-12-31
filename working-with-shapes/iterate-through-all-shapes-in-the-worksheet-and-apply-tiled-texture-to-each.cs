using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ApplyTiledTextureToShapes
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine workbook source: first argument is path, otherwise create a demo workbook.
            string workbookPath = args.Length > 0 ? args[0] : "DemoWorkbook.xlsx";

            Workbook workbook = null;
            Worksheet worksheet = null;

            try
            {
                if (File.Exists(workbookPath))
                {
                    // Load existing workbook
                    workbook = new Workbook(workbookPath);
                    Console.WriteLine($"Loaded workbook from \"{workbookPath}\".");
                }
                else
                {
                    // Create a new workbook with a single worksheet and add a sample shape
                    workbook = new Workbook();
                    worksheet = workbook.Worksheets[0];
                    worksheet.Name = "Sheet1";

                    // Add a rectangle shape so the demo has something to work on
                    worksheet.Shapes.AddRectangle(2, 0, 1, 0, 150, 100);
                    Console.WriteLine("Created new workbook with a sample rectangle shape.");
                }

                // Ensure we have a worksheet reference
                if (worksheet == null)
                {
                    worksheet = workbook.Worksheets[0];
                }

                // Iterate through all shapes in the worksheet
                int shapeCount = worksheet.Shapes.Count;
                Console.WriteLine($"Worksheet \"{worksheet.Name}\" contains {shapeCount} shape(s).");

                for (int i = 0; i < shapeCount; i++)
                {
                    Shape shape = worksheet.Shapes[i];
                    Console.WriteLine($"Processing Shape {i + 1}/{shapeCount}: Type={shape.Type}, Name={shape.Name}");

                    // Set the fill type to Texture
                    shape.Fill.FillType = FillType.Texture;

                    // Access the TextureFill object (created automatically after setting FillType)
                    TextureFill textureFill = shape.Fill.TextureFill;

                    // Apply a built‑in texture type (makes the effect visible)
                    textureFill.Type = TextureType.BlueTissuePaper;

                    // Enable tiling
                    textureFill.IsTiling = true;

                    // Adjust tile scaling to demonstrate tiling effect
                    textureFill.Scale = 0.5; // 50% of original size
                    textureFill.Transparency = 0.0; // fully opaque

                    Console.WriteLine($"  -> Tiled texture applied (IsTiling={textureFill.IsTiling}, Type={textureFill.Type})");
                }

                // Save the modified workbook
                string outputPath = Path.Combine(Path.GetDirectoryName(workbookPath) ?? "", "Output_TiledTexture.xlsx");
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved with tiled textures to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while applying tiled textures:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Dispose workbook if needed (Aspose.Cells implements IDisposable)
                workbook?.Dispose();
            }
        }
    }
}