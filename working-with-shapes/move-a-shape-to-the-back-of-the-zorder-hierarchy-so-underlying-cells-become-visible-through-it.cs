using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeZOrderDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define file paths
            string outputPathInitial = "ShapeFrontDemo.xlsx";
            string outputPathFinal = "ShapeBackDemo.xlsx";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate some sample data in cells that will be covered by the shape
                worksheet.Cells["A1"].PutValue("Header");
                worksheet.Cells["A2"].PutValue("Row 1");
                worksheet.Cells["A3"].PutValue("Row 2");
                worksheet.Cells["B1"].PutValue("Value");
                worksheet.Cells["B2"].PutValue(123);
                worksheet.Cells["B3"].PutValue(456);

                // Add a rectangle shape that covers cells A1:B3
                // Parameters: upper left row, upper left column, top offset, left offset, height, width
                // Using pixel offsets of 0 for simplicity
                Shape rectangle = worksheet.Shapes.AddRectangle(0, 0, 0, 0, 150, 300);
                rectangle.Name = "CoverRectangle";

                // Set a solid fill so the shape initially hides the cells
                rectangle.Fill.FillType = FillType.Solid;
                rectangle.Fill.SolidFill.Color = System.Drawing.Color.FromArgb(128, System.Drawing.Color.Yellow); // semi‑transparent yellow

                // Ensure the shape is placed in front (default) and save the initial workbook
                workbook.Save(outputPathInitial);
                Console.WriteLine($"Initial workbook saved with shape in front: {Path.GetFullPath(outputPathInitial)}");

                // Move the shape to the back of the Z‑order hierarchy
                // Passing a negative value sends the shape to the back; using -1 moves it one step back,
                // using a large negative value ensures it goes to the very back.
                rectangle.ToFrontOrBack(-1000);
                Console.WriteLine("Shape moved to the back of the Z‑order.");

                // Save the workbook after moving the shape
                workbook.Save(outputPathFinal);
                Console.WriteLine($"Final workbook saved with shape at back: {Path.GetFullPath(outputPathFinal)}");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}