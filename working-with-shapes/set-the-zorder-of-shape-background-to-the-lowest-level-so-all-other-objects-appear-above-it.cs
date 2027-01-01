// Title: How to send a "Background" shape to the back of an Excel worksheet using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# move shape to back of worksheet | set shape ZOrderPosition to 0 in Aspose.Cells | place background rectangle behind other objects in Excel using Aspose.Cells | Aspose.Cells find shape by name and change its Z-order | C# Aspose.Cells send shape to back of Z-order stack
// Tags: Aspose.Cells shape ZOrderPosition | C# send shape to back in Excel | Excel worksheet background shape layering | Aspose.Cells locate shape by name | Aspose.Cells modify shape Z-order

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The example loads an Excel workbook, searches for a shape named "Background" (creating one if missing), sets its ZOrderPosition to 0 to place it behind all other objects, and saves the updated workbook.
class Program
{
    static void Main()
    {
        // Path to the source workbook. Change as needed.
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";

        try
        {
            // Load the workbook. If the file does not exist, create a new workbook for demonstration.
            Workbook workbook;
            if (System.IO.File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                workbook = new Workbook();
                Console.WriteLine($"Input file not found. Created a new workbook for demo.");
            }

            // Work with the first worksheet.
            Worksheet worksheet = workbook.Worksheets[0];

            // Try to locate a shape named "Background".
            Shape backgroundShape = null;
            foreach (Shape shape in worksheet.Shapes)
            {
                if (shape.Name.Equals("Background", StringComparison.OrdinalIgnoreCase))
                {
                    backgroundShape = shape;
                    break;
                }
            }

            // If the shape does not exist, create a simple rectangle and name it "Background".
            if (backgroundShape == null)
            {
                Console.WriteLine("Shape \"Background\" not found. Creating a demo background shape.");
                // Parameters: upper left row, upper left column, upper left row offset, upper left column offset,
                // height (pixels), width (pixels)
                backgroundShape = worksheet.Shapes.AddRectangle(0, 0, 0, 0, 300, 500);
                backgroundShape.Name = "Background";

                // Give it a visible fill so you can see the effect.
                backgroundShape.Fill.FillType = FillType.Solid;
                backgroundShape.Fill.SolidFill.Color = System.Drawing.Color.LightGray;
            }

            // Set the Z‑order to the lowest level.
            // ZOrderPosition = 0 puts the shape at the back of the Z‑order stack.
            backgroundShape.ZOrderPosition = 0;
            Console.WriteLine("Set \"Background\" shape Z‑order to the lowest level.");

            // Alternatively you could use ToFrontOrBack with a large negative number:
            // backgroundShape.ToFrontOrBack(-1000);

            // Save the modified workbook.
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
