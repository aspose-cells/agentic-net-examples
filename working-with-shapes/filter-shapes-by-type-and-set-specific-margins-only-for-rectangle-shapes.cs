using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Drawing.Texts;

namespace AsposeCellsShapeMarginDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Iterate through all shapes on the worksheet
                    foreach (Shape shape in sheet.Shapes)
                    {
                        // Filter only rectangle auto shapes
                        // AutoShapeType is the property that defines the specific shape type
                        if (shape.AutoShapeType == AutoShapeType.Rectangle)
                        {
                            // Access the text alignment object of the shape
                            ShapeTextAlignment alignment = shape.TextBody.TextAlignment;

                            // Set explicit margins (values are in points)
                            alignment.TopMarginPt = 10.0;      // 10 points top margin
                            alignment.BottomMarginPt = 10.0;   // 10 points bottom margin
                            alignment.LeftMarginPt = 5.0;      // 5 points left margin
                            alignment.RightMarginPt = 5.0;     // 5 points right margin

                            // Disable automatic margin calculation to enforce the values above
                            alignment.IsAutoMargin = false;

                            Console.WriteLine($"Rectangle shape (ID={shape.Id}) on sheet \"{sheet.Name}\" margins set.");
                        }
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}