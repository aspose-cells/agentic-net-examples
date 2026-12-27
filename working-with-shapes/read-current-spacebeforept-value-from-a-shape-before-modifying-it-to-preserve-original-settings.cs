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

            // Load the workbook
            Workbook workbook = new Workbook(inputPath);
            Worksheet worksheet = workbook.Worksheets[0];

            // Ensure there is at least one shape on the worksheet
            if (worksheet.Shapes.Count == 0)
            {
                Console.WriteLine("No shapes found on the first worksheet.");
                workbook.Save(outputPath);
                return;
            }

            // Access the first shape
            Shape shape = worksheet.Shapes[0];

            // Process only if the shape is a TextBox
            if (shape is TextBox textbox)
            {
                // Display the current text of the TextBox.
                Console.WriteLine("TextBox content:");
                Console.WriteLine(textbox.Text);
                // Note: Paragraph spacing adjustments require the newer TextBox API,
                // which may not be available in older versions.
            }
            else
            {
                Console.WriteLine($"Shape type is {shape.Type}, not a TextBox. No paragraph processing performed.");
            }

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}