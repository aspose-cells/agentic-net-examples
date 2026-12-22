using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        try
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            // Load the workbook
            var workbook = new Workbook(inputPath);

            // Get the first worksheet
            var worksheet = workbook.Worksheets[0];

            // Locate the SmartArt shape (if any) and adjust its Z‑order
            foreach (Shape shape in worksheet.Shapes)
            {
                // Aspose.Cells provides IsSmartArt to identify SmartArt shapes
                if (shape.IsSmartArt)
                {
                    // Bring to front logic – BringToFront method is not available in this version.
                    // As an alternative, set a high ZOrderPosition value.
                    try
                    {
                        shape.ZOrderPosition = int.MaxValue;
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Failed to adjust Z‑order: {ex.Message}");
                    }

                    break; // Assuming only one SmartArt needs adjustment
                }
            }

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}