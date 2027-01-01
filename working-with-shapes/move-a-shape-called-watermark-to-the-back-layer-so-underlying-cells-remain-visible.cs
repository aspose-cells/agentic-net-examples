using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main(string[] args)
    {
        // Paths to the input and output Excel files.
        // Adjust these paths as needed for your environment.
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        // Load the workbook.
        Workbook workbook;
        try
        {
            workbook = new Workbook(inputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error loading workbook '{inputPath}': {ex.Message}");
            return;
        }

        bool watermarkMoved = false;

        // Iterate through all worksheets to locate the shape named "Watermark".
        foreach (Worksheet worksheet in workbook.Worksheets)
        {
            foreach (Shape shape in worksheet.Shapes)
            {
                if (!string.IsNullOrEmpty(shape.Name) &&
                    shape.Name.Equals("Watermark", StringComparison.OrdinalIgnoreCase))
                {
                    // Send the shape to the back layer.
                    // Passing a negative value moves the shape backward in the Z‑order.
                    shape.ToFrontOrBack(-1);
                    Console.WriteLine($"Shape 'Watermark' moved to back on worksheet '{worksheet.Name}'.");
                    watermarkMoved = true;
                    break; // Assuming only one watermark per workbook.
                }
            }

            if (watermarkMoved)
                break;
        }

        if (!watermarkMoved)
        {
            Console.WriteLine("No shape named 'Watermark' was found in the workbook.");
        }

        // Save the modified workbook.
        try
        {
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error saving workbook: {ex.Message}");
        }
    }
}