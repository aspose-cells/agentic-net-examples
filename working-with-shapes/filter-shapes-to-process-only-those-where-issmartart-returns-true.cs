using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsSmartArtFilter
{
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "Input.xlsx";

            // Verify that the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" was not found.");
                return;
            }

            try
            {
                // Load the workbook from the specified file
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets in the workbook
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Get the collection of shapes on the current worksheet
                    ShapeCollection shapes = sheet.Shapes;

                    // Loop through each shape and process only SmartArt shapes
                    foreach (Shape shape in shapes)
                    {
                        try
                        {
                            // Check if the shape is a SmartArt object
                            if (shape.IsSmartArt)
                            {
                                // Output the shape's name and indicate that it is a SmartArt object
                                Console.WriteLine($"SmartArt found on sheet '{sheet.Name}':");
                                Console.WriteLine($"  Name: {shape.Name}");
                                // Additional processing for SmartArt can be added here
                            }
                        }
                        catch (Exception exShape)
                        {
                            // Handle any unexpected errors while processing an individual shape
                            Console.WriteLine($"Error processing shape '{shape.Name}': {exShape.Message}");
                        }
                    }
                }

                // Save the workbook if any modifications were made (optional)
                // workbook.Save("Output.xlsx");
            }
            catch (Exception ex)
            {
                // Catch any unexpected errors and display a friendly message
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}