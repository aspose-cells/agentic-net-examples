using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ReflectionDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Add a rectangle shape to the worksheet
                // Parameters: upper left row, upper left column, upper left offset in pixels,
                // lower right row, lower right column, lower right offset in pixels, width, height
                // Using simple overload: AddRectangle(int upperLeftRow, int upperLeftColumn, int upperLeftRowOffset,
                // int upperLeftColumnOffset, int width, int height)
                Shape shape = worksheet.Shapes.AddRectangle(1, 0, 1, 0, 150, 100);

                // Access the reflection effect of the shape
                ReflectionEffect reflection = shape.Reflection;

                // Set the required reflection properties
                reflection.Size = 30;   // Size in percentage (0-100)
                reflection.Blur = 5;    // Blur radius in points

                // Optionally, set the reflection type to Custom to ensure custom values are used
                reflection.Type = ReflectionEffectType.Custom;

                // Save the workbook to a file
                string outputPath = "ReflectionShapeDemo.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"Reflection Size set to {reflection.Size} points.");
                Console.WriteLine($"Reflection Blur set to {reflection.Blur} points.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while applying reflection settings:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}