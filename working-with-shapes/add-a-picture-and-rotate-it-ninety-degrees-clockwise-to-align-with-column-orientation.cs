using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AddAndRotatePicture
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the picture file.
                string picturePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "sample.png");

                // Ensure the picture file exists.
                EnsureSampleImage(picturePath);

                // Create a new workbook.
                Workbook workbook = new Workbook();

                // Access the first worksheet.
                Worksheet sheet = workbook.Worksheets[0];

                // Add the picture using a FileStream (required overload).
                Picture picture;
                using (FileStream pictureStream = new FileStream(picturePath, FileMode.Open, FileAccess.Read))
                {
                    picture = sheet.Shapes.AddPicture(1, 1, 0, 0, pictureStream);
                }

                // Rotate the picture 90 degrees clockwise.
                picture.RotationAngle = 90;

                // Optional: make the picture free‑floating.
                picture.Placement = PlacementType.FreeFloating;

                // Save the workbook.
                string outputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "RotatedPicture.xlsx");
                workbook.Save(outputPath);

                Console.WriteLine($"Picture added and rotated successfully. Workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while adding and rotating the picture:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a simple PNG image if the specified file does not exist.
        /// </summary>
        /// <param name="path">Full path to the image file.</param>
        private static void EnsureSampleImage(string path)
        {
            try
            {
                if (File.Exists(path))
                    return;

                // A 1x1 pixel transparent PNG (base64 encoded).
                const string base64Png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+X6V8AAAAASUVORK5CYII=";
                byte[] pngBytes = Convert.FromBase64String(base64Png);
                File.WriteAllBytes(path, pngBytes);

                Console.WriteLine($"Sample image created at: {path}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to create sample image: {ex.Message}");
                throw;
            }
        }
    }
}