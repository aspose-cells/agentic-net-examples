// Title: Unlock every shape in an Excel worksheet by clearing the IsLocked property with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells how to programmatically unlock all shapes in an Excel workbook | iterate through ShapeCollection and set IsLocked false using Aspose.Cells .NET | remove shape protection from all worksheets with Aspose.Cells API | batch unlock Excel shapes in C# without user interaction | Aspose.Cells unlock locked shapes when saving workbook
// Tags: unlock shape IsLocked property Aspose.Cells | iterate ShapeCollection to modify shapes C# | remove locked flag from Excel shapes .NET | batch shape unlocking using Aspose.Cells API | programmatic shape protection removal Excel

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The example loads an Excel workbook, iterates over each worksheet's ShapeCollection, sets each shape's IsLocked property to false, and saves the workbook, effectively unlocking all shapes programmatically.
class Program
{
    static void Main(string[] args)
    {
        // Paths to the input and output Excel files.
        // Adjust these paths as needed for your environment.
        string inputPath = "input.xlsx";
        string outputPath = "output_unlocked_shapes.xlsx";

        // Verify that the input file exists.
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook from the input file.
            Workbook workbook = new Workbook(inputPath);

            // Iterate through each worksheet in the workbook.
            foreach (Worksheet worksheet in workbook.Worksheets)
            {
                // Get the collection of shapes on the current worksheet.
                ShapeCollection shapes = worksheet.Shapes;

                // Iterate through all shapes and clear the Locked flag.
                for (int i = 0; i < shapes.Count; i++)
                {
                    Shape shape = shapes[i];

                    // Unlock the shape. The Shape class exposes an IsLocked property.
                    shape.IsLocked = false;
                }
            }

            // Save the modified workbook to the output path.
            workbook.Save(outputPath);
            Console.WriteLine($"All shapes have been unlocked. Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Output any unexpected errors.
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}
