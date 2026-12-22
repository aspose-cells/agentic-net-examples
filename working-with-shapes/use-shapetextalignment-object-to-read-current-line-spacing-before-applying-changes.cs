using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";

        try
        {
            // Verify that the input workbook exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" was not found.");
                return;
            }

            // Load the existing workbook
            Workbook workbook = new Workbook(inputPath);

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Ensure the worksheet contains at least one shape
            if (sheet.Shapes.Count == 0)
            {
                Console.WriteLine("Error: No shapes were found on the first worksheet.");
                return;
            }

            // Get the first shape on the sheet
            Shape shape = sheet.Shapes[0];

            // Example: read current horizontal alignment (line spacing is not supported for shapes)
            TextAlignmentType currentHAlign = shape.TextHorizontalAlignment;
            Console.WriteLine("Current horizontal alignment: " + currentHAlign);

            // Modify the horizontal alignment as needed (e.g., set to Center)
            shape.TextHorizontalAlignment = TextAlignmentType.Center;

            // Save the workbook with the changes
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Catch any unexpected errors
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}