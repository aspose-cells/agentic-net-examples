// Title: How to retrieve and log X/Y coordinates of all connection points of a straight connector shape using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# get connector shape connection points coordinates | C# example to list X and Y of a straight connector shape in an Excel workbook with Aspose.Cells | How to use GetConnectionPoints method on a connector shape in Aspose.Cells for .NET | Retrieve connector auto‑shape points for analysis in an Aspose.Cells workbook | Log connector shape connection point coordinates to console in a .xlsx file using Aspose.Cells
// Tags: Aspose.Cells GetConnectionPoints API | connector shape coordinate extraction C# | Excel workbook shape analysis Aspose.Cells | straight connector auto shape Aspose.Cells | logging shape connection points .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ConnectorConnectionPointsDemo
{
    // The sample creates a new workbook, adds a straight connector auto‑shape, calls GetConnectionPoints to obtain an array of X‑Y point pairs, iterates through the array printing each point’s coordinates, and saves the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Add a straight connector shape to the worksheet.
                //    The AddAutoShape method parameters: type, topRow, top, leftColumn, left, height, width.
                Shape connector = worksheet.Shapes.AddAutoShape(
                    AutoShapeType.StraightConnector,
                    topRow: 2,
                    top: 50,
                    leftColumn: 2,
                    left: 50,
                    height: 100,
                    width: 100);

                if (connector == null)
                {
                    Console.WriteLine("Failed to create the connector shape.");
                    return;
                }

                // 3. Retrieve all connection points of the connector shape.
                //    GetConnectionPoints returns an array of [X, Y] pairs (in points).
                float[][] connectionPoints = connector.GetConnectionPoints();

                if (connectionPoints == null || connectionPoints.Length == 0)
                {
                    Console.WriteLine("No connection points were found for the shape.");
                }
                else
                {
                    Console.WriteLine("Connector Shape Connection Points:");
                    for (int i = 0; i < connectionPoints.Length; i++)
                    {
                        float x = connectionPoints[i][0];
                        float y = connectionPoints[i][1];
                        Console.WriteLine($"Point {i + 1}: X = {x}, Y = {y}");
                    }
                }

                // 4. Save the workbook (optional, just to demonstrate that the shape exists in the file).
                string outputPath = "ConnectorConnectionPointsDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors.
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
