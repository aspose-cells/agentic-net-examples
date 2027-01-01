using System;
using System.IO;
using Aspose.Cells;

namespace ExtractWorksheetBackgroundImage
{
    class Program
    {
        /// <summary>
        /// Extracts the background image of the first worksheet in the specified workbook
        /// and saves it as a separate image file.
        /// </summary>
        /// <param name="args">
        /// args[0] - Path to the source Excel file (required).
        /// args[1] - Path to the output image file (optional, defaults to "background_image.png").
        /// </param>
        static void Main(string[] args)
        {
            try
            {
                // Validate input arguments
                if (args == null || args.Length == 0)
                {
                    Console.WriteLine("Usage: ExtractWorksheetBackgroundImage <input_excel_path> [output_image_path]");
                    return;
                }

                string inputExcelPath = args[0];
                string outputImagePath = args.Length > 1 ? args[1] : "background_image.png";

                // Verify that the input file exists
                if (!File.Exists(inputExcelPath))
                {
                    Console.WriteLine($"Error: The file \"{inputExcelPath}\" does not exist.");
                    return;
                }

                // Ensure the output directory exists
                try
                {
                    string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputImagePath));
                    if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                    {
                        Directory.CreateDirectory(outputDir);
                    }
                }
                catch (Exception dirEx)
                {
                    Console.WriteLine("Failed to prepare output directory:");
                    Console.WriteLine(dirEx.Message);
                    return;
                }

                // Load the workbook (Workbook implements IDisposable)
                using (Workbook workbook = new Workbook(inputExcelPath))
                {
                    // Ensure there is at least one worksheet
                    if (workbook.Worksheets.Count == 0)
                    {
                        Console.WriteLine("Error: The workbook does not contain any worksheets.");
                        return;
                    }

                    // Get the first worksheet (change the index if needed)
                    Worksheet worksheet = workbook.Worksheets[0];

                    // Retrieve the background image as a byte array
                    byte[] backgroundImageData = worksheet.BackgroundImage;

                    if (backgroundImageData == null || backgroundImageData.Length == 0)
                    {
                        Console.WriteLine("The selected worksheet does not have a background image.");
                        return;
                    }

                    // Write the image data to the output file
                    try
                    {
                        File.WriteAllBytes(outputImagePath, backgroundImageData);
                        Console.WriteLine($"Background image extracted successfully and saved to \"{outputImagePath}\" ({backgroundImageData.Length} bytes).");
                    }
                    catch (Exception writeEx)
                    {
                        Console.WriteLine("Failed to write the background image file:");
                        Console.WriteLine(writeEx.Message);
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}