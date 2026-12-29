using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ClearTextboxContent
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input workbook that contains a textbox shape.
            // Adjust the file name as needed; the file must exist in the same folder as the executable
            // or provide a full path.
            string inputPath = "input.xlsx";
            string outputPath = "output_cleared.xlsx";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Access the collection of shapes on the worksheet.
                    ShapeCollection shapes = sheet.Shapes;

                    // Iterate over each shape.
                    for (int i = 0; i < shapes.Count; i++)
                    {
                        Shape shape = shapes[i];

                        // Check if the shape is a textbox.
                        // Use the MsoDrawingType property to identify textbox shapes.
                        if (shape.MsoDrawingType == MsoDrawingType.TextBox)
                        {
                            Console.WriteLine($"Found TextBox shape \"{shape.Name}\" on sheet \"{sheet.Name}\". Clearing its text.");

                            // Clear the displayed text. Setting to empty string removes all content.
                            shape.Text = string.Empty;

                            // Optionally, also clear the alternative text (AltText) if needed.
                            shape.AlternativeText = string.Empty;
                        }
                    }
                }

                // Save the modified workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Successfully cleared textbox content and saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}