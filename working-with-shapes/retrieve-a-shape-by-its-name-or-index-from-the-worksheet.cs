using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class RetrieveShapeExample
{
    static void Main()
    {
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";

        // Verify that the input file exists before loading
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Input file \"{inputPath}\" not found.");
            return;
        }

        Workbook workbook;
        try
        {
            workbook = new Workbook(inputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to load workbook: {ex.Message}");
            return;
        }

        Worksheet worksheet = workbook.Worksheets[0];

        // ------------------------------
        // Retrieve a shape by its name
        // ------------------------------
        string shapeName = "MyShape";
        Shape shapeByName = null;

        try
        {
            shapeByName = worksheet.Shapes[shapeName];
            if (shapeByName != null)
            {
                Console.WriteLine($"Shape found by name: {shapeByName.Name}, Type: {shapeByName.Type}");
            }
        }
        catch (ArgumentException)
        {
            Console.WriteLine($"No shape with name \"{shapeName}\" was found.");
        }

        // ------------------------------
        // Retrieve a shape by its index
        // ------------------------------
        int shapeIndex = 0; // example: first shape in the collection
        Shape shapeByIndex = null;

        if (shapeIndex >= 0 && shapeIndex < worksheet.Shapes.Count)
        {
            shapeByIndex = worksheet.Shapes[shapeIndex];
            Console.WriteLine($"Shape found by index: {shapeByIndex.Name}, Type: {shapeByIndex.Type}");
        }
        else
        {
            Console.WriteLine($"Shape index {shapeIndex} is out of range. Total shapes: {worksheet.Shapes.Count}");
        }

        // Save the workbook (if any modifications were made)
        try
        {
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }
}