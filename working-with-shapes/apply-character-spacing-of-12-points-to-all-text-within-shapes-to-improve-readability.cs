using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Drawing.Texts;

class Program
{
    static void Main(string[] args)
    {
        // Determine input and output file paths
        string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
        string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

        // Verify that the input file exists
        if (!System.IO.File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Iterate through each worksheet
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Iterate through each shape in the worksheet
                foreach (Shape shape in sheet.Shapes)
                {
                    // Apply character spacing of 1.2 points
                    // TextOptions.Spacing is measured in points
                    shape.TextOptions.Spacing = 1.2;

                    // If the shape contains a TextBox (or any shape that has a TextBody),
                    // also apply spacing to its TextBody (some shapes expose TextBody separately)
                    if (shape is TextBox textBox)
                    {
                        textBox.TextOptions.Spacing = 1.2;
                    }
                }
            }

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Successfully applied character spacing and saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}