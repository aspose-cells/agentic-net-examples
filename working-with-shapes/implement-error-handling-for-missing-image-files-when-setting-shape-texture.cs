// Title: Adding file‑existence checks and fallback texture when setting a shape’s texture fill in Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells set shape texture from external image with file existence validation | Aspose.Cells apply texture fill to a rectangle shape and fallback to built‑in texture if image missing | How to read image bytes and use them as a tiled texture fill for a shape in Aspose.Cells | Handle missing image file when assigning texture to a shape in Aspose.Cells .NET | Error handling for workbook save after applying shape texture in Aspose.Cells
// Tags: shape texture fill Aspose.Cells | validate image file existence C# | fallback to built‑in texture Aspose.Cells | read image bytes for texture fill | error handling workbook save Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The example demonstrates how to verify that an external image file exists before using it as a texture fill for a rectangle shape in Aspose.Cells for .NET. It reads the image bytes when the file is present, applies the image as a tiled and scaled texture, and falls back to a built‑in blue tissue‑paper texture when the file is missing or unreadable. The code also includes error handling for reading the image and for saving the workbook.
class Program
{
    static void Main(string[] args)
    {
        // ------------------------------------------------------------
        // Expect the full path to an image file as the first argument.
        // ------------------------------------------------------------
        if (args.Length == 0)
        {
            Console.WriteLine("Usage: Program.exe <imageFilePath>");
            return;
        }

        string imagePath = args[0];
        byte[] imageData = null;
        bool imageLoaded = false;

        // ------------------------------------------------------------
        // Validate the image file existence and read its bytes.
        // ------------------------------------------------------------
        if (!File.Exists(imagePath))
        {
            Console.WriteLine($"Error: Image file not found at '{imagePath}'.");
        }
        else
        {
            try
            {
                imageData = File.ReadAllBytes(imagePath);
                imageLoaded = true;
                Console.WriteLine($"Image file loaded successfully ({imageData.Length} bytes).");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error reading image file: {ex.Message}");
            }
        }

        // ------------------------------------------------------------
        // Create a new workbook and add a rectangle shape.
        // ------------------------------------------------------------
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];

        // Add a rectangle shape (row, column, top, left, height, width)
        Shape shape = sheet.Shapes.AddRectangle(1, 0, 1, 0, 150, 300);
        shape.Name = "TextureShape";

        // Set the fill type to texture.
        shape.Fill.FillType = FillType.Texture;
        TextureFill textureFill = shape.Fill.TextureFill;

        // ------------------------------------------------------------
        // Apply texture: use custom image if available, otherwise fallback.
        // ------------------------------------------------------------
        if (imageLoaded)
        {
            // Use the loaded image as the texture.
            textureFill.ImageData = imageData;
            textureFill.IsTiling = true;      // Tile the picture.
            textureFill.Scale = 0.8;           // Scale the texture.
            Console.WriteLine("Custom image applied as texture.");
        }
        else
        {
            // Fallback to a built‑in texture type.
            textureFill.Type = TextureType.BlueTissuePaper;
            textureFill.IsTiling = true;
            Console.WriteLine("Fallback to built‑in texture type.");
        }

        // ------------------------------------------------------------
        // Save the workbook.
        // ------------------------------------------------------------
        string outFile = "TextureShapeDemo.xlsx";
        try
        {
            workbook.Save(outFile);
            Console.WriteLine($"Workbook saved to '{outFile}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }
}
