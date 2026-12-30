using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace TextureFillExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to an image file that does NOT exist (to trigger an exception)
            string invalidImagePath = Path.Combine(Environment.CurrentDirectory, "nonexistent_image.png");

            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Add a rectangle shape that will receive the texture fill
            // Parameters: upper left row, upper left column, upper left row offset, upper left column offset, width, height
            Shape rectangle = worksheet.Shapes.AddRectangle(2, 0, 0, 0, 200, 150);

            // Set the fill type to Texture so we can assign a TextureFill object
            rectangle.Fill.FillType = FillType.Texture;

            // Obtain the TextureFill object from the shape's Fill format
            TextureFill textureFill = rectangle.Fill.TextureFill;

            // Attempt to load image data for the texture inside a try‑catch block
            try
            {
                // This will throw if the file does not exist or cannot be read
                byte[] imageData = File.ReadAllBytes(invalidImagePath);

                // Assign the image data to the texture fill
                textureFill.ImageData = imageData;

                // Optional: configure additional texture properties
                textureFill.IsTiling = true;
                textureFill.Scale = 0.8;

                Console.WriteLine("Texture image loaded successfully.");
            }
            catch (Exception ex)
            {
                // Handle any exception that occurs while loading the image
                Console.WriteLine($"Error loading texture image from '{invalidImagePath}': {ex.Message}");
                // You may choose to fall back to a built‑in texture type instead
                textureFill.Type = TextureType.BlueTissuePaper;
                textureFill.IsTiling = true;
                Console.WriteLine("Fell back to built‑in texture type: BlueTissuePaper.");
            }

            // Save the workbook to verify that the shape and its fill are applied
            string outputPath = Path.Combine(Environment.CurrentDirectory, "TextureFillResult.xlsx");
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to: {outputPath}");
        }
    }
}