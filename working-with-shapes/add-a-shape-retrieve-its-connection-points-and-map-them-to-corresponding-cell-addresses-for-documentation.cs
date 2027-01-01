// Title: Map Aspose.Cells rectangle shape connection points to nearest Excel cell addresses using C#
// Common Searches: C# Aspose.Cells get connection points of a shape and find the corresponding cell address | convert shape connection point coordinates to an A1 cell reference with Aspose.Cells .NET | retrieve rectangle shape connection points and map them to worksheet cells in Aspose.Cells | Aspose.Cells map shape connection points to the nearest Excel cell using C# | calculate cell address from shape offset using Aspose.Cells GetConnectionPoints method
// Tags: Aspose.Cells shape point to cell conversion | C# rectangle shape coordinate mapping | GetConnectionPoints method example Aspose.Cells | Excel A1 address from shape offset .NET | worksheet cell lookup for shape anchor

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeConnectionPointsDemo
{
    // The example creates a workbook, adds a rectangle shape anchored at cell B2, retrieves its connection points via GetConnectionPoints, computes the nearest worksheet cell for each point using proportional offsets based on the shape's pixel dimensions, and saves the workbook as an XLSX file.
    class Program
    {
        /// <param name="shape">The shape whose connection point is being mapped.</param>
        /// <param name="point">A float[2] array where point[0] = X offset, point[1] = Y offset (in points).</param>
        /// <param name="worksheet">Worksheet that contains the shape.</param>
        /// <returns>Cell address (e.g., "B3") that is closest to the connection point.</returns>
        private static string MapPointToCell(Shape shape, float[] point, Worksheet worksheet)
        {
            if (shape == null) throw new ArgumentNullException(nameof(shape));
            if (point == null || point.Length != 2) throw new ArgumentException("Point must be a float[2] array.", nameof(point));
            if (worksheet == null) throw new ArgumentNullException(nameof(worksheet));

            // Conversion factor from pixels to points (Aspose.Cells default DPI = 96)
            const float pixelsToPoints = 72f / 96f; // 0.75

            // Shape size in points
            float shapeWidthPoints = shape.Width * pixelsToPoints;
            float shapeHeightPoints = shape.Height * pixelsToPoints;

            // Proportional offset of the point inside the shape
            float colProportion = shapeWidthPoints == 0 ? 0 : point[0] / shapeWidthPoints;
            float rowProportion = shapeHeightPoints == 0 ? 0 : point[1] / shapeHeightPoints;

            // Clamp to [0,1]
            colProportion = Math.Max(0, Math.Min(1, colProportion));
            rowProportion = Math.Max(0, Math.Min(1, rowProportion));

            // Approximate column/row offset from the shape's upper‑left cell
            int colOffset = (int)Math.Floor(colProportion);
            int rowOffset = (int)Math.Floor(rowProportion);

            // Target cell indices
            int targetRow = shape.UpperLeftRow + rowOffset;
            int targetColumn = shape.UpperLeftColumn + colOffset;

            // Ensure indices are within worksheet bounds
            targetRow = Math.Max(0, Math.Min(worksheet.Cells.MaxDataRow, targetRow));
            targetColumn = Math.Max(0, Math.Min(worksheet.Cells.MaxDataColumn, targetColumn));

            // Return the A1‑style address
            return worksheet.Cells[targetRow, targetColumn].Name;
        }

        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Add a rectangle shape starting at cell B2 (row 1, column 1).
                Shape rectangle = worksheet.Shapes.AddRectangle(
                    topRow: 1,          // B2 row
                    top: 0,             // pixel offset from the top of the row
                    leftColumn: 1,      // B column
                    left: 0,            // pixel offset from the left of the column
                    height: 120,        // height in pixels
                    width: 200);        // width in pixels

                // Apply visual formatting.
                rectangle.Fill.SolidFill.Color = Color.LightBlue;
                rectangle.Line.Weight = 2;
                // Note: Line color property may not be available in older Aspose.Cells versions.
                // rectangle.Line.Color = Color.DarkBlue; // Removed for compatibility.

                // 3. Retrieve the connection points of the shape.
                float[][] connectionPoints = rectangle.GetConnectionPoints();

                // 4. Output raw connection points and map each to an approximate cell.
                Console.WriteLine("Connection Points for the rectangle shape:");
                for (int i = 0; i < connectionPoints.Length; i++)
                {
                    float[] pt = connectionPoints[i];
                    string cellAddress = MapPointToCell(rectangle, pt, worksheet);
                    Console.WriteLine($"  Point {i + 1}: X={pt[0]:F2} pt, Y={pt[1]:F2} pt => Approx. Cell: {cellAddress}");
                }

                // 5. Save the workbook.
                string outputPath = "ShapeConnectionPointsDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to '{outputPath}'. Open it to view the shape.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
