using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Drawing.Texts;

class Program
{
    static void Main(string[] args)
    {
        // Path to the input workbook. Change this to a valid file on your system.
        const string inputPath = "input.xlsx";

        // Verify that the file exists before attempting to load it.
        if (!System.IO.File.Exists(inputPath))
        {
            Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook.
            Workbook workbook = new Workbook(inputPath);
            Worksheet worksheet = workbook.Worksheets[0];

            // Ensure that the worksheet contains at least one shape.
            if (worksheet.Shapes.Count == 0)
            {
                Console.WriteLine("Error: No shapes were found in the first worksheet.");
                return;
            }

            // Retrieve the first shape (you can change the index or locate a shape by name if needed).
            Shape shape = worksheet.Shapes[0];

            // Access the text alignment object of the shape.
            ShapeTextAlignment alignment = shape.TextBody.TextAlignment;

            // Retrieve the margin values (in points).
            double topMargin = alignment.TopMarginPt;
            double leftMargin = alignment.LeftMarginPt;
            double bottomMargin = alignment.BottomMarginPt;
            double rightMargin = alignment.RightMarginPt;

            // Output the retrieved values.
            Console.WriteLine("Current text margins for shape \"{0}\":", shape.Name);
            Console.WriteLine($"Top Margin (pt)   : {topMargin}");
            Console.WriteLine($"Left Margin (pt)  : {leftMargin}");
            Console.WriteLine($"Bottom Margin (pt): {bottomMargin}");
            Console.WriteLine($"Right Margin (pt) : {rightMargin}");
        }
        catch (Exception ex)
        {
            // Print any unexpected errors.
            Console.WriteLine("An exception occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}