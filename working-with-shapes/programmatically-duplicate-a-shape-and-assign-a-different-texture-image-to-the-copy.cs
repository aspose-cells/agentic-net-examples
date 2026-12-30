using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeDuplicateWithTexture
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input workbook, original texture, and new texture
            string inputWorkbookPath = "input.xlsx";
            string originalTexturePath = "originalTexture.png";
            string newTexturePath = "newTexture.png";
            string outputWorkbookPath = "output.xlsx";

            try
            {
                // ------------------------------------------------------------
                // 1. Load or create a workbook
                // ------------------------------------------------------------
                Workbook workbook;
                if (File.Exists(inputWorkbookPath))
                {
                    workbook = new Workbook(inputWorkbookPath);
                    Console.WriteLine($"Loaded workbook \"{inputWorkbookPath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    Console.WriteLine("Created a new workbook because input file was not found.");
                }

                // ------------------------------------------------------------
                // 2. Get the first worksheet
                // ------------------------------------------------------------
                Worksheet worksheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 3. Ensure there is at least one shape to duplicate
                // ------------------------------------------------------------
                Shape originalShape;
                if (worksheet.Shapes.Count > 0)
                {
                    originalShape = worksheet.Shapes[0];
                    Console.WriteLine($"Using existing shape \"{originalShape.Name}\" for duplication.");
                }
                else
                {
                    // Add a simple rectangle shape as the source shape
                    RectangleShape rectShape = worksheet.Shapes.AddRectangle(2, 0, 2, 0, 150, 100);
                    originalShape = rectShape;
                    originalShape.Name = "SourceRectangle";
                    Console.WriteLine("Added a new rectangle shape to serve as the source shape.");

                    // Apply an initial texture fill if a texture file is available
                    if (File.Exists(originalTexturePath))
                    {
                        originalShape.Fill.FillType = FillType.Texture;
                        originalShape.Fill.TextureFill.ImageData = File.ReadAllBytes(originalTexturePath);
                        originalShape.Fill.TextureFill.IsTiling = true;
                        Console.WriteLine($"Applied original texture from \"{originalTexturePath}\" to the source shape.");
                    }
                }

                // ------------------------------------------------------------
                // 4. Duplicate the shape
                // ------------------------------------------------------------
                // Place the copy a few rows/columns away from the original
                int copyUpperLeftRow = originalShape.UpperLeftRow + 5;
                int copyUpperLeftColumn = originalShape.UpperLeftColumn + 5;
                int copyHeight = originalShape.Height;
                int copyWidth = originalShape.Width;

                // AddCopy returns the duplicated Shape object
                Shape copiedShape = worksheet.Shapes.AddCopy(
                    originalShape,
                    copyUpperLeftRow,
                    copyUpperLeftColumn,
                    copyHeight,
                    copyWidth);

                copiedShape.Name = "CopiedShape";
                Console.WriteLine($"Duplicated shape. Name set to \"{copiedShape.Name}\".");

                // ------------------------------------------------------------
                // 5. Assign a different texture image to the copied shape
                // ------------------------------------------------------------
                if (File.Exists(newTexturePath))
                {
                    copiedShape.Fill.FillType = FillType.Texture;
                    copiedShape.Fill.TextureFill.ImageData = File.ReadAllBytes(newTexturePath);
                    copiedShape.Fill.TextureFill.IsTiling = false; // Example: no tiling for the new texture
                    copiedShape.Fill.TextureFill.Scale = 1.0;      // Full size
                    Console.WriteLine($"Applied new texture from \"{newTexturePath}\" to the copied shape.");
                }
                else
                {
                    Console.WriteLine($"Warning: The new texture image file \"{newTexturePath}\" was not found. Skipping texture assignment.");
                }

                // ------------------------------------------------------------
                // 6. Save the workbook
                // ------------------------------------------------------------
                workbook.Save(outputWorkbookPath);
                Console.WriteLine($"Workbook saved successfully as \"{outputWorkbookPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}