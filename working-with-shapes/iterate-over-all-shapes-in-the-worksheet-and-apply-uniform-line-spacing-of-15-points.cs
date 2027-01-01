using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeLineSpacingDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input and output workbooks.
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            Workbook workbook = null;

            // Load an existing workbook if it exists; otherwise create a new one with sample shapes.
            if (File.Exists(inputPath))
            {
                try
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook \"{inputPath}\": {ex.Message}");
                    return;
                }
            }
            else
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a new workbook with sample shapes.");
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];

                // Add sample text boxes.
                Shape txtBox1 = ws.Shapes.AddTextBox(2, 0, 2, 0, 200, 100);
                txtBox1.Text = "First line\r\nSecond line\r\nThird line";

                Shape txtBox2 = ws.Shapes.AddTextBox(10, 0, 2, 0, 200, 100);
                txtBox2.Text = "Another shape\r\nWith multiple\r\nLines";

                // Add a shape without text.
                ws.Shapes.AddRectangle(18, 0, 2, 0, 100, 150);
            }

            // Iterate through each worksheet.
            foreach (Worksheet worksheet in workbook.Worksheets)
            {
                ShapeCollection shapes = worksheet.Shapes;
                Console.WriteLine($"Worksheet \"{worksheet.Name}\" contains {shapes.Count} shape(s).");

                for (int i = 0; i < shapes.Count; i++)
                {
                    Shape shape = shapes[i];

                    try
                    {
                        // Check if the shape contains any text.
                        if (string.IsNullOrEmpty(shape.Text))
                        {
                            Console.WriteLine($"Shape #{i} (type: {shape.GetType().Name}) does not contain text. Skipping.");
                            continue;
                        }

                        Console.WriteLine($"Processing Shape #{i} (type: {shape.GetType().Name}).");

                        // Aspose.Cells does not expose line‑spacing settings for shape text.
                        // As a placeholder, you could adjust the font size uniformly if needed.
                        // Example: shape.Font.Size = 12; // Uncomment to set a uniform font size.

                        // If future versions add line‑spacing support, it would be applied here.
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Shape #{i} (type: {shape.GetType().Name}) could not be processed: {ex.Message}");
                    }
                }
            }

            // Save the workbook.
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}