using System;
using System.IO;
using Aspose.Cells;

namespace WorksheetBackgroundImageDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source PNG file (ensure the file exists at this location)
            const string pngFilePath = "background.png";

            // Verify the PNG file exists
            if (!File.Exists(pngFilePath))
            {
                Console.WriteLine($"Error: PNG file not found at path \"{pngFilePath}\".");
                return;
            }

            // Read the PNG file into a byte array
            byte[] pngBytes;
            try
            {
                pngBytes = File.ReadAllBytes(pngFilePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to read PNG file: {ex.Message}");
                return;
            }

            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Assign the image bytes as the worksheet background image
            try
            {
                sheet.BackgroundImage = pngBytes;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to set background image: {ex.Message}");
                return;
            }

            // Save the workbook to verify the background image was applied
            const string outputPath = "WorkbookWithBackground.xlsx";
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}