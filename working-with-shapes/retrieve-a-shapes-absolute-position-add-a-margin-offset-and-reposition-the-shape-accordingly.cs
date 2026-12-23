// Title: Read a shape's absolute position and shift it by pixel margins using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells get shape absolute coordinates and move shape by pixels | add left and top pixel margin to an Excel rectangle shape with Aspose.Cells | retrieve and adjust LeftToCorner and TopToCorner properties of a shape in Aspose.Cells | shift worksheet shape position using pixel offset in Aspose.Cells C# | Aspose.Cells example for repositioning a shape with margin offsets
// Tags: Aspose.Cells shape coordinate retrieval | C# modify LeftToCorner TopToCorner properties | apply pixel margin to Excel shape | move rectangle shape in XLSX workbook | Aspose.Cells shape repositioning example

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapePositionDemo
{
    // The sample creates a new workbook, inserts a rectangle shape, reads its absolute LeftToCorner and TopToCorner values, adds specified X and Y pixel margins, updates the shape's position with the new coordinates, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Output workbook path
                string outputPath = "ShapePositionDemo.xlsx";

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Add a rectangle shape so we have a shape to work with
                // Parameters: upper left row, upper left column, top offset, left offset, height, width
                // Row and column indices are zero‑based
                Shape shape = sheet.Shapes.AddRectangle(2, 2, 0, 0, 100, 200);
                Console.WriteLine($"Added rectangle shape. Initial LeftToCorner={shape.LeftToCorner}, TopToCorner={shape.TopToCorner}");

                // Retrieve the shape's absolute position
                int originalLeft = shape.LeftToCorner;
                int originalTop = shape.TopToCorner;
                Console.WriteLine($"Original absolute position: Left={originalLeft}, Top={originalTop}");

                // Define margin offsets (pixels)
                int marginX = 30; // move right by 30 pixels
                int marginY = 20; // move down by 20 pixels

                // Apply the margin offsets
                shape.LeftToCorner = originalLeft + marginX;
                shape.TopToCorner = originalTop + marginY;
                Console.WriteLine($"Applied margins. New LeftToCorner={shape.LeftToCorner}, TopToCorner={shape.TopToCorner}");

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
