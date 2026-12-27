using System;
using System.IO;
using Aspose.Cells;

namespace ApplyBackgroundImages
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the folder that contains background images.
            // The folder must exist and contain at least one image file.
            string imagesFolder = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Images");

            if (!Directory.Exists(imagesFolder))
            {
                Console.WriteLine($"Error: Images folder not found at '{imagesFolder}'.");
                return;
            }

            // Load all image file paths (supporting common formats).
            string[] imageFiles = Directory.GetFiles(imagesFolder, "*.*", SearchOption.TopDirectoryOnly);
            if (imageFiles.Length == 0)
            {
                Console.WriteLine($"Error: No image files found in '{imagesFolder}'.");
                return;
            }

            // Create a new workbook with a few worksheets.
            Workbook workbook = new Workbook();

            // Ensure we have at least 5 worksheets for demonstration.
            const int requiredSheets = 5;
            while (workbook.Worksheets.Count < requiredSheets)
            {
                workbook.Worksheets.Add();
            }

            // Apply background images based on worksheet index.
            for (int i = 0; i < workbook.Worksheets.Count; i++)
            {
                Worksheet sheet = workbook.Worksheets[i];
                // Choose an image cyclically from the collection.
                string imagePath = imageFiles[i % imageFiles.Length];

                try
                {
                    if (!File.Exists(imagePath))
                    {
                        Console.WriteLine($"Warning: Image file not found at '{imagePath}'. Skipping worksheet '{sheet.Name}'.");
                        continue;
                    }

                    // Read image bytes and assign to the worksheet's BackgroundImage property.
                    byte[] imageData = File.ReadAllBytes(imagePath);
                    sheet.BackgroundImage = imageData;

                    Console.WriteLine($"Worksheet '{sheet.Name}' (index {i}) assigned background image '{Path.GetFileName(imagePath)}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to set background for worksheet '{sheet.Name}' using image '{imagePath}'. Exception: {ex.Message}");
                }
            }

            // Save the workbook.
            string outputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "WorkbookWithBackgrounds.xlsx");
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
            }
        }
    }
}