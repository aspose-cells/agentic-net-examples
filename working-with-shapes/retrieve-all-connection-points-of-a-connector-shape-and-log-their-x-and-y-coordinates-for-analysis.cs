// Title: How to retrieve and log all connector shape connection points (X and Y) with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# get connector shape connection points coordinates | C# retrieve X Y positions of a straight connector in Excel using Aspose.Cells | GetConnectionPoints method example for Aspose.Cells drawing shapes | Log connector shape points to console with Aspose.Cells .NET API | Extract connection point coordinates from Excel connector shape in C#
// Tags: Aspose.Cells GetConnectionPoints API | connector shape coordinate extraction C# | Excel drawing connector shape Aspose.Cells | retrieve shape connection points .NET | log connector point coordinates C#

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ConnectorConnectionPointsDemo
{
    // The example creates a workbook, adds a straight connector auto‑shape, calls GetConnectionPoints to obtain each connection point, iterates through the returned float arrays to output the X and Y coordinates, and saves the workbook as an .xlsx file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Add a straight connector shape.
                // Parameters: AutoShapeType, upperLeftRow, upperLeftColumn,
                // upperLeftRowOffset, upperLeftColumnOffset, width, height
                Shape connector = worksheet.Shapes.AddAutoShape(
                    AutoShapeType.StraightConnector,
                    2,          // upper left row
                    0,          // upper left column
                    2,          // row offset (pixels)
                    0,          // column offset (pixels)
                    200,        // width (pixels)
                    0);         // height (pixels) – connectors are essentially lines

                // Retrieve all connection points of the connector shape
                float[][] connectionPoints = connector.GetConnectionPoints();

                if (connectionPoints == null || connectionPoints.Length == 0)
                {
                    Console.WriteLine("No connection points were returned for the connector shape.");
                }
                else
                {
                    Console.WriteLine($"Connector shape contains {connectionPoints.Length} connection point(s):");
                    for (int i = 0; i < connectionPoints.Length; i++)
                    {
                        float x = connectionPoints[i][0];
                        float y = connectionPoints[i][1];
                        Console.WriteLine($"Point {i + 1}: X = {x}, Y = {y}");
                    }
                }

                // Save the workbook to verify that the shape is persisted (optional)
                const string outputFile = "ConnectorConnectionPoints.xlsx";
                workbook.Save(outputFile);
                Console.WriteLine($"Workbook saved successfully to \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
