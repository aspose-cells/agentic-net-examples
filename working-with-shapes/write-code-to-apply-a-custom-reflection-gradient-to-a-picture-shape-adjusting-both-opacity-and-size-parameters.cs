using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        const string imagePath = "sample_picture.png";
        const string outputPath = "ReflectionGradientDemo.xlsx";

        try
        {
            // -------------------------------------------------
            // 1. Ensure a simple PNG image exists (1x1 pixel)
            // -------------------------------------------------
            if (!File.Exists(imagePath))
            {
                const string base64Png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+XK6cAAAAASUVORK5CYII=";
                byte[] pngBytes = Convert.FromBase64String(base64Png);
                File.WriteAllBytes(imagePath, pngBytes);
            }

            // -------------------------------------------------
            // 2. Create a new workbook and add the picture shape
            // -------------------------------------------------
            var workbook = new Workbook();
            var sheet = workbook.Worksheets[0];

            Picture picture;
            // Use the overload that accepts a Stream
            using (FileStream fs = new FileStream(imagePath, FileMode.Open, FileAccess.Read))
            {
                picture = sheet.Shapes.AddPicture(2, 2, 2, 2, fs);
            }

            // Optionally set explicit size (points)
            picture.Width = 300;
            picture.Height = 200;

            // -------------------------------------------------
            // 3. Configure a custom reflection gradient
            // -------------------------------------------------
            ReflectionEffect reflection = picture.Reflection;
            reflection.Type = ReflectionEffectType.Custom;
            reflection.Size = 70;               // 70% of the shape height
            reflection.Transparency = 0.3;      // 30% transparent
            reflection.Blur = 5;                // Blur radius in points
            reflection.Distance = 10;           // Distance from the shape in points
            reflection.Direction = 90;          // Direction of the gradient ramp (degrees)
            reflection.FadeDirection = 90;      // Offset direction for the fade (degrees)
            reflection.RotWithShape = true;     // Keep reflection aligned when shape rotates

            // -------------------------------------------------
            // 4. Save the workbook
            // -------------------------------------------------
            workbook.Save(outputPath);

            // -------------------------------------------------
            // 5. Inform the user
            // -------------------------------------------------
            Console.WriteLine("Workbook saved to: " + outputPath);
            Console.WriteLine("Reflection gradient applied:");
            Console.WriteLine($"  Size = {reflection.Size}%");
            Console.WriteLine($"  Transparency = {reflection.Transparency * 100}%");
            Console.WriteLine($"  Blur = {reflection.Blur}");
            Console.WriteLine($"  Distance = {reflection.Distance}");
            Console.WriteLine($"  Direction = {reflection.Direction}°");
            Console.WriteLine($"  FadeDirection = {reflection.FadeDirection}°");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}