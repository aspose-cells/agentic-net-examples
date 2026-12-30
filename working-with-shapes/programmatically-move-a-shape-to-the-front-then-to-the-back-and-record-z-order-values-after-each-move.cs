using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeZOrderDemo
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

                // Add two overlapping rectangle shapes
                // Shape 1
                // Parameters: upperLeftRow, upperLeftColumn, top, left, height, width
                Shape shape1 = worksheet.Shapes.AddRectangle(5, 2, 0, 0, 100, 200);
                shape1.Name = "Shape1";

                // Shape 2 (will overlap shape1)
                Shape shape2 = worksheet.Shapes.AddRectangle(6, 3, 20, 20, 100, 200);
                shape2.Name = "Shape2";

                // Initial Z‑order values (index in the Shapes collection)
                Console.WriteLine("Initial Z‑order:");
                PrintZOrder(worksheet, shape1);
                PrintZOrder(worksheet, shape2);

                // Bring shape2 to the front (positive orders)
                shape2.ToFrontOrBack(1); // one step forward
                Console.WriteLine("\nAfter moving Shape2 to the front:");
                PrintZOrder(worksheet, shape1);
                PrintZOrder(worksheet, shape2);

                // Send shape2 to the back (negative orders)
                shape2.ToFrontOrBack(-2); // two steps backward to ensure it is at the back
                Console.WriteLine("\nAfter moving Shape2 to the back:");
                PrintZOrder(worksheet, shape1);
                PrintZOrder(worksheet, shape2);

                // Save the workbook to verify the visual result
                string outputPath = "ShapeZOrderDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"\nWorkbook saved to \"{outputPath}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        // Helper method to print the Z‑order of a shape.
        // The Z‑order is approximated by the shape's index in the Shapes collection
        // (0 = backmost).
        private static void PrintZOrder(Worksheet worksheet, Shape shape)
        {
            try
            {
                int zOrder = worksheet.Shapes.IndexOf(shape);
                Console.WriteLine($"{shape.Name} Z‑order = {zOrder}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to retrieve Z‑order for {shape.Name}: {ex.Message}");
            }
        }
    }
}