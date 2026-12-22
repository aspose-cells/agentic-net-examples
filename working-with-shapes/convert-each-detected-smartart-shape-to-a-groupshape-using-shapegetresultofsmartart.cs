using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace SmartArtConversion
{
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            try
            {
                // Verify that the input file exists to avoid FileNotFoundException
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file not found: {Path.GetFullPath(inputPath)}");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets in the workbook
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Get the collection of shapes on the current worksheet
                    ShapeCollection shapes = sheet.Shapes;

                    // Loop backwards so that removal of shapes does not affect the index
                    for (int i = shapes.Count - 1; i >= 0; i--)
                    {
                        Shape shape = shapes[i];

                        // Identify SmartArt shapes
                        if (shape.IsSmartArt)
                        {
                            // Convert the SmartArt shape to a GroupShape
                            GroupShape group = shape.GetResultOfSmartArt();

                            // Remove the original SmartArt shape from the worksheet
                            shapes.RemoveAt(i);

                            // The resulting GroupShape is already added to the worksheet by GetResultOfSmartArt,
                            // so no further insertion is required.
                        }
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to: {Path.GetFullPath(outputPath)}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}