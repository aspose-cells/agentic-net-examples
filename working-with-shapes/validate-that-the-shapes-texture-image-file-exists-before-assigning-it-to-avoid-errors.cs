using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace TextureFillValidationDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Expect the texture image file path as the first argument.
            // If not provided, use a default path (you can change it as needed).
            string texturePath = args.Length > 0 ? args[0] : "texture.png";

            // Verify that the file exists before proceeding.
            if (!File.Exists(texturePath))
            {
                Console.Error.WriteLine($"Error: Texture image file not found at path \"{texturePath}\".");
                Console.Error.WriteLine("Please provide a valid image file path as a command‑line argument or place the file at the default location.");
                return;
            }

            try
            {
                // Load the image bytes.
                byte[] imageBytes = File.ReadAllBytes(texturePath);

                // Create a new workbook.
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Add a rectangle shape to demonstrate texture fill.
                // Parameters: upper left row, upper left column, top offset, left offset, height, width
                Shape shape = worksheet.Shapes.AddRectangle(2, 0, 0, 0, 150, 300);

                // Set the shape's fill type to Texture.
                shape.Fill.FillType = FillType.Texture;

                // Access the TextureFill object.
                TextureFill textureFill = shape.Fill.TextureFill;

                // Assign the image data safely (we already verified the file exists).
                textureFill.ImageData = imageBytes;

                // Optional: configure additional texture properties.
                textureFill.IsTiling = true;               // Tile the picture.
                textureFill.Scale = 0.8;                    // Scale the texture.
                textureFill.Transparency = 0.1;             // Slight transparency.
                // Use a valid texture type; Unknown indicates a custom image.
                textureFill.Type = TextureType.Unknown;

                // Save the workbook.
                string outputPath = "TextureFillDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\" with texture applied from \"{texturePath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An unexpected error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}