// Title: How to check shape size against texture image dimensions and enable tiling only when needed using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set texture fill IsTiling only if shape is larger than the image | C# retrieve PNG pixel width and height via reflection before applying texture fill in Aspose.Cells | prevent texture tiling when the texture image exceeds the shape size in Aspose.Cells | conditionally configure TilePicOption based on shape and image dimensions with Aspose.Cells .NET | compare shape pixel dimensions with image size before using texture fill in an Excel workbook
// Tags: conditional IsTiling Aspose.Cells | shape pixel size vs image dimensions C# | reflection based image size retrieval .NET | TilePicOption usage Aspose.Cells | rectangle shape texture fill Aspose.Cells

using System;
using System.IO;
using System.Reflection;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeTextureTilingCheck
{
    // The example loads a PNG image using reflection to obtain its pixel width and height, creates a rectangle shape in a new workbook, assigns the image bytes to the shape's texture fill, and sets IsTiling only when the shape's pixel dimensions exceed those of the image. When tiling is enabled, TilePicOption is configured before saving the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the image that will be used for texture fill.
            string imagePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "sample.png");

            if (!File.Exists(imagePath))
            {
                Console.WriteLine($"Error: Image file not found at '{imagePath}'.");
                return;
            }

            // Load the image dimensions using reflection to avoid a direct dependency on System.Drawing.Common.
            int imagePixelWidth = 0;
            int imagePixelHeight = 0;
            object imgObj = null;
            try
            {
                Assembly drawingAssembly = Assembly.Load("System.Drawing.Common");
                Type imageType = drawingAssembly.GetType("System.Drawing.Image");
                MethodInfo fromFile = imageType.GetMethod("FromFile", new[] { typeof(string) });
                imgObj = fromFile.Invoke(null, new object[] { imagePath });

                PropertyInfo widthProp = imageType.GetProperty("Width");
                PropertyInfo heightProp = imageType.GetProperty("Height");
                imagePixelWidth = (int)widthProp.GetValue(imgObj);
                imagePixelHeight = (int)heightProp.GetValue(imgObj);
                Console.WriteLine($"Image dimensions: {imagePixelWidth}x{imagePixelHeight} pixels.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading image dimensions: {ex.Message}");
                return;
            }

            // Create a new workbook and get the first worksheet.
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Define shape dimensions (in pixels).
            int shapeUpperRow = 2;
            int shapeUpperColumn = 1;
            int shapeLowerRow = 10;
            int shapeLowerColumn = 5;
            int shapeWidthPixels = 400;   // Width in pixels
            int shapeHeightPixels = 300;  // Height in pixels

            // Add a rectangle shape.
            Shape shape = worksheet.Shapes.AddRectangle(
                shapeUpperRow,
                shapeUpperColumn,
                shapeLowerRow,
                shapeLowerColumn,
                shapeWidthPixels,
                shapeHeightPixels);

            Console.WriteLine($"Shape dimensions: {shapeWidthPixels}x{shapeHeightPixels} pixels.");

            // Set the shape's fill type to texture.
            shape.Fill.FillType = FillType.Texture;
            TextureFill textureFill = shape.Fill.TextureFill;

            // Assign the image data to the texture fill.
            try
            {
                textureFill.ImageData = File.ReadAllBytes(imagePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error reading image bytes: {ex.Message}");
                return;
            }

            // Enable tiling only if the shape is larger than the image.
            bool shouldTile = shapeWidthPixels > imagePixelWidth || shapeHeightPixels > imagePixelHeight;
            textureFill.IsTiling = shouldTile;
            Console.WriteLine($"IsTiling set to: {textureFill.IsTiling} (Shape larger than image: {shouldTile})");

            // Configure tile options when tiling is enabled.
            if (textureFill.IsTiling)
            {
                TilePicOption tileOption = new TilePicOption
                {
                    ScaleX = 1.0,
                    ScaleY = 1.0,
                    OffsetX = 0,
                    OffsetY = 0
                };
                textureFill.TilePicOption = tileOption;
                Console.WriteLine("TilePicOption configured.");
            }

            // Save the workbook.
            string outputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "ShapeTextureTilingDemo.xlsx");
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
            }

            // Dispose the image object via reflection.
            try
            {
                if (imgObj != null)
                {
                    MethodInfo disposeMethod = imgObj.GetType().GetMethod("Dispose");
                    disposeMethod?.Invoke(imgObj, null);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error disposing image: {ex.Message}");
            }
        }
    }
}
