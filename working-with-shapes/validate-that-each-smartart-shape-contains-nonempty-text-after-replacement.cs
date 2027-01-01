using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class SmartArtValidator
{
    static void Main()
    {
        const string inputPath = "input.xlsx";
        const string outputPath = "validated_output.xlsx";

        try
        {
            // Ensure the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Iterate through each worksheet in the workbook
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Iterate through each shape on the worksheet
                foreach (Shape shape in sheet.Shapes)
                {
                    // Check if the shape is a SmartArt object
                    if (shape.IsSmartArt)
                    {
                        // Retrieve the text associated with the SmartArt shape (if any)
                        string shapeText = shape.Text?.Trim();

                        // Validate that the text is not null or empty
                        if (string.IsNullOrEmpty(shapeText))
                        {
                            Console.WriteLine(
                                $"Empty SmartArt detected in worksheet '{sheet.Name}', shape name '{shape.Name}'.");
                        }
                    }
                }
            }

            // Save the workbook after validation (if any changes were made)
            workbook.Save(outputPath);
            Console.WriteLine($"Validation completed. Output saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            // Catch any unexpected exceptions to prevent the program from crashing
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}