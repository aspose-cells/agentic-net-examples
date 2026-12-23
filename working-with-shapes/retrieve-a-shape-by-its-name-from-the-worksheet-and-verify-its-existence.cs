using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class RetrieveShapeByName
{
    static void Main()
    {
        try
        {
            string inputPath = "input.xlsx";

            // Load workbook if file exists; otherwise create a new one.
            Workbook workbook = File.Exists(inputPath) ? new Workbook(inputPath) : new Workbook();

            // Access the first worksheet.
            Worksheet worksheet = workbook.Worksheets[0];

            // Name of the shape to retrieve.
            string shapeName = "MyShape";

            // Retrieve the shape by its name.
            Shape shape = worksheet.Shapes[shapeName];

            // Report whether the shape exists.
            if (shape != null)
            {
                Console.WriteLine($"Shape '{shapeName}' exists on worksheet '{worksheet.Name}'.");
            }
            else
            {
                Console.WriteLine($"Shape '{shapeName}' does NOT exist on worksheet '{worksheet.Name}'.");
            }

            // Save the workbook.
            string outputPath = "output.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}