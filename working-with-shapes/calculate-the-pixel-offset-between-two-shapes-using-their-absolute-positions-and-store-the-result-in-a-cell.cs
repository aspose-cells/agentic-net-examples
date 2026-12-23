// Title: Compute pixel offset between two free‑floating shapes and write the results to Excel cells using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# get absolute pixel position of a shape | calculate horizontal and vertical pixel distance between two shapes in Excel with Aspose.Cells | store shape offset values in worksheet cells using Aspose.Cells .NET | determine Euclidean distance between free‑floating shapes in an Excel workbook via C# | retrieve shape Left and Top properties in Aspose.Cells and compute offset
// Tags: retrieve shape Left Top coordinates Aspose.Cells | compute horizontal vertical pixel offset between shapes | store computed offsets in Excel cells using Aspose.Cells | free‑floating shape placement handling Aspose.Cells | calculate Euclidean distance of shapes in .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapePixelOffsetDemo
{
    // The example creates a workbook, adds two free‑floating rectangle shapes with specific row/column and pixel offsets, obtains their absolute Left and Top pixel coordinates, calculates the X, Y, and Euclidean pixel distances between them, writes these values into cells A1:B3, and saves the file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output Excel file
            string outputPath = "ShapePixelOffsetDemo.xlsx";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 2. Add two rectangle shapes with known positions
                // ------------------------------------------------------------
                // Shape 1: placed at row 2, column 2 with pixel offsets 10 (top) and 15 (left)
                Shape shape1 = sheet.Shapes.AddRectangle(
                    2,          // upper left row index (zero‑based)
                    2,          // upper left column index (zero‑based)
                    10,         // vertical offset inside the cell (pixels)
                    15,         // horizontal offset inside the cell (pixels)
                    120,        // width in pixels
                    80);        // height in pixels

                shape1.Name = "Shape1";
                shape1.Placement = PlacementType.FreeFloating; // shape does not move with cells

                // Shape 2: placed at row 5, column 4 with pixel offsets 30 (top) and 40 (left)
                Shape shape2 = sheet.Shapes.AddRectangle(
                    5,          // upper left row index
                    4,          // upper left column index
                    30,         // vertical offset (pixels)
                    40,         // horizontal offset (pixels)
                    150,        // width (pixels)
                    100);       // height (pixels)

                shape2.Name = "Shape2";
                shape2.Placement = PlacementType.FreeFloating;

                // ------------------------------------------------------------
                // 3. Retrieve the absolute pixel positions of each shape
                // ------------------------------------------------------------
                // Aspose.Cells provides Top and Left properties that give the absolute
                // pixel coordinates of a shape relative to the worksheet.
                int shape1AbsX = (int)shape1.Left;
                int shape1AbsY = (int)shape1.Top;

                int shape2AbsX = (int)shape2.Left;
                int shape2AbsY = (int)shape2.Top;

                // ------------------------------------------------------------
                // 4. Calculate pixel offset between the two shapes
                // ------------------------------------------------------------
                int offsetX = Math.Abs(shape2AbsX - shape1AbsX);
                int offsetY = Math.Abs(shape2AbsY - shape1AbsY);
                double euclideanDistance = Math.Sqrt(offsetX * offsetX + offsetY * offsetY);

                // ------------------------------------------------------------
                // 5. Store the results in cells
                // ------------------------------------------------------------
                sheet.Cells["A1"].PutValue("Offset X (pixels)");
                sheet.Cells["B1"].PutValue(offsetX);

                sheet.Cells["A2"].PutValue("Offset Y (pixels)");
                sheet.Cells["B2"].PutValue(offsetY);

                sheet.Cells["A3"].PutValue("Euclidean distance (pixels)");
                sheet.Cells["B3"].PutValue(euclideanDistance);

                // ------------------------------------------------------------
                // 6. Save the workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{Path.GetFullPath(outputPath)}'.");
                Console.WriteLine($"Shape1 absolute position: ({shape1AbsX}, {shape1AbsY})");
                Console.WriteLine($"Shape2 absolute position: ({shape2AbsX}, {shape2AbsY})");
                Console.WriteLine($"Offset X = {offsetX} px, Offset Y = {offsetY} px, Distance = {euclideanDistance:F2} px");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors
                Console.WriteLine("An error occurred while calculating shape offsets:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
