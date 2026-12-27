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

            // Verify that the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found.");
                return;
            }

            // Load the workbook (lifecycle rule: load)
            Workbook workbook = new Workbook(inputPath);

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Update the target cell that the SmartArt is linked to
            Cell targetCell = sheet.Cells["B2"]; // adjust address as needed
            targetCell.PutValue(12345); // new value

            // Locate the SmartArt shape; Aspose.Cells automatically updates linked SmartArt on save
            foreach (Shape shape in sheet.Shapes)
            {
                // Use IsSmartArt property to identify SmartArt shapes
                if (shape.IsSmartArt)
                {
                    // No explicit refresh method is required; break after finding the shape
                    break; // assume only one linked SmartArt
                }
            }

            // Ensure the output directory exists
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the workbook (lifecycle rule: save)
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}