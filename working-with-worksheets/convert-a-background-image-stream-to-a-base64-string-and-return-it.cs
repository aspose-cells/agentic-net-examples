using System;
using System.IO;
using Aspose.Cells;

namespace BackgroundImageToBase64
{
    class Program
    {
        /// <summary>
        /// Loads an image file, assigns it as the worksheet background,
        /// extracts the raw background image bytes from the worksheet,
        /// converts those bytes to a Base64 string and returns it.
        /// </summary>
        /// <param name="imagePath">Full path to the image file to be used as background.</param>
        /// <returns>Base64 representation of the background image.</returns>
        static string ConvertBackgroundImageToBase64(string imagePath)
        {
            if (string.IsNullOrWhiteSpace(imagePath))
                throw new ArgumentException("Image path must be a non‑empty string.", nameof(imagePath));

            if (!File.Exists(imagePath))
                throw new FileNotFoundException($"Image file not found: {imagePath}");

            // Read the image file into a byte array.
            byte[] imageBytes = File.ReadAllBytes(imagePath);

            // Create a new workbook and get the first worksheet.
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Assign the image as the worksheet background.
            worksheet.BackgroundImage = imageBytes;

            // Retrieve the background image bytes from the worksheet.
            // The property returns the same byte array that was set.
            byte[] backgroundBytes = worksheet.BackgroundImage;

            if (backgroundBytes == null || backgroundBytes.Length == 0)
                throw new InvalidOperationException("Background image bytes are empty after assignment.");

            // Convert the byte array to a Base64 string.
            string base64String = Convert.ToBase64String(backgroundBytes);
            return base64String;
        }

        static void Main(string[] args)
        {
            try
            {
                // Expect the image file path as the first argument.
                if (args.Length == 0)
                {
                    Console.WriteLine("Usage: BackgroundImageToBase64 <imageFilePath>");
                    return;
                }

                string imagePath = args[0];
                string base64 = ConvertBackgroundImageToBase64(imagePath);

                Console.WriteLine("Base64 representation of the background image:");
                Console.WriteLine(base64);
            }
            catch (Exception ex)
            {
                // Output full exception details for troubleshooting.
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.ToString());
            }
        }
    }
}