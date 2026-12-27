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
            const string outputPath = "output.pdf";

            // Verify that the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            // Load the existing workbook
            Workbook workbook = new Workbook(inputPath);

            // Iterate through all worksheets in the workbook
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Get the collection of shapes on the current worksheet
                ShapeCollection shapes = sheet.Shapes;

                // Loop through each shape to find SmartArt (Diagram) objects
                foreach (Shape shape in shapes)
                {
                    // Identify SmartArt shapes. In Aspose.Cells, SmartArt is represented as a Group shape.
                    // Direct type check is omitted for compatibility; rely on IsSmartArt property.
                    if (shape.IsSmartArt)
                    {
                        // Aspose.Cells does not expose a direct Diagram API for editing SmartArt nodes.
                        // If needed, you can extract the SmartArt as an image or handle it via Aspose.Slides.
                        Console.WriteLine($"Found SmartArt shape on sheet \"{sheet.Name}\". Modification of SmartArt nodes is not supported directly by Aspose.Cells.");
                    }
                }
            }

            // Export the (potentially) modified workbook to a PDF file
            workbook.Save(outputPath, SaveFormat.Pdf);
            Console.WriteLine($"Workbook successfully saved as PDF: {outputPath}");
        }
        catch (Exception ex)
        {
            // Log any unexpected errors
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}