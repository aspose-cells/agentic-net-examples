// Title: How to assign a PNG byte array to a shape's TextureFill.Image in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set PNG image as texture fill for a rectangle shape | Assign image byte array to Shape.Fill.TextureFill.ImageData using Aspose.Cells .NET | Load PNG from file and apply as tiled texture to Excel shape with Aspose.Cells | C# Aspose.Cells texture fill image from stream for shape | How to use TextureFill.ImageData property in Aspose.Cells to fill shape with PNG
// Tags: shape texture fill from png byte array | Aspose.Cells set texture fill image | TextureFill.ImageData assignment in .NET | apply tiled png texture to Excel shape | C# load png into shape fill using Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeTextureFillDemo
{
    // The example reads a PNG file into a byte array, creates a workbook, adds a rectangle shape, sets its FillType to Texture, assigns the PNG byte array to the shape's TextureFill.ImageData, optionally configures tiling, transparency, and scale, and saves the workbook as an Excel file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the PNG image that will be used as texture fill.
            string pngPath = "texture.png";

            if (!File.Exists(pngPath))
            {
                Console.WriteLine($"Error: PNG file not found at '{pngPath}'.");
                return;
            }

            byte[] imageData;
            try
            {
                // Load the PNG image data into a byte array.
                imageData = File.ReadAllBytes(pngPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to read PNG file: {ex.Message}");
                return;
            }

            // Create a new workbook and get the first worksheet.
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Add a rectangle shape to the worksheet.
            // Parameters: upper left row, upper left column, top offset, left offset, height, width
            Shape rectangle = sheet.Shapes.AddRectangle(2, 0, 2, 0, 200, 300);

            // Set the shape's fill type to Texture.
            rectangle.Fill.FillType = FillType.Texture;

            // Access the TextureFill object.
            TextureFill textureFill = rectangle.Fill.TextureFill;

            // Assign the PNG image data to the texture fill.
            textureFill.ImageData = imageData;

            // Optional: configure additional texture fill properties.
            textureFill.IsTiling = true;          // Tile the image across the shape.
            textureFill.Transparency = 0.0;       // No transparency.
            textureFill.Scale = 1.0;              // Original size.

            // Save the workbook with the textured shape.
            string outputPath = "ShapeTextureFill.xlsx";
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}
