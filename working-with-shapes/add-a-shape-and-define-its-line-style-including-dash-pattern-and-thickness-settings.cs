using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeLineStyleDemo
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

                // ------------------------------------------------------------
                // Add a line shape to the worksheet
                // Parameters: topRow, top (pixel offset), leftColumn, left (pixel offset), height, width
                // Here we create a horizontal line 200 pixels long.
                // ------------------------------------------------------------
                LineShape line = worksheet.Shapes.AddLine(
                    topRow: 2,      // Upper left row index
                    top: 0,         // Vertical offset in pixels
                    leftColumn: 2,  // Upper left column index
                    left: 0,        // Horizontal offset in pixels
                    height: 0,      // Height (0 for a straight line)
                    width: 200);    // Width of the line

                // Ensure the shape does not move/size with cells
                line.Placement = PlacementType.FreeFloating;

                // ------------------------------------------------------------
                // Define line style: dash pattern and thickness (weight)
                // ------------------------------------------------------------
                line.Line.DashStyle = MsoLineDashStyle.DashLongDash; // Example dash‑long‑dash pattern
                line.Line.Weight = 3;                                 // 3 points thick
                line.Line.SolidFill.Color = Color.DarkRed;            // Set line color

                // ------------------------------------------------------------
                // Add a second line with a different style to demonstrate variety
                // ------------------------------------------------------------
                LineShape line2 = worksheet.Shapes.AddLine(
                    topRow: 5,
                    top: 0,
                    leftColumn: 2,
                    left: 0,
                    height: 0,
                    width: 200);

                line2.Placement = PlacementType.FreeFloating;
                line2.Line.DashStyle = MsoLineDashStyle.Solid; // Solid line
                line2.Line.Weight = 5;                         // Thicker line
                line2.Line.SolidFill.Color = Color.Blue;       // Set line color

                // Hide gridlines for clearer visual output
                worksheet.IsGridlinesVisible = false;

                // Save the workbook
                string outputPath = "ShapeLineStyleDemo.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Line 1: DashStyle = {0}, Weight = {1} pt, Color = {2}",
                    line.Line.DashStyle, line.Line.Weight, line.Line.SolidFill.Color.Name);
                Console.WriteLine("Line 2: DashStyle = {0}, Weight = {1} pt, Color = {2}",
                    line2.Line.DashStyle, line2.Line.Weight, line2.Line.SolidFill.Color.Name);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the shape:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}