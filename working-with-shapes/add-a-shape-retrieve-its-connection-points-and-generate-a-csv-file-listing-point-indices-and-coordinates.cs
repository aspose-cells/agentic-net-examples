// Title: Create a rectangle shape in an Excel worksheet, retrieve its connection points, and export them to a CSV file with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# get rectangle shape connection points | how to export shape connection points to CSV using Aspose.Cells .NET | retrieve connection point coordinates of a shape in an Excel workbook with Aspose.Cells | C# example for Aspose.Cells GetConnectionPoints method | save shape connection points as CSV file in .NET
// Tags: Aspose.Cells GetConnectionPoints API | add rectangle shape to Excel worksheet Aspose.Cells | export shape coordinates to CSV C# | write connection points array to CSV file | Aspose.Cells shape connection points extraction

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeConnectionPointsCsv
{
    // The sample creates a new workbook, adds a rectangle shape to the first worksheet, extracts the shape's connection points using GetConnectionPoints, writes each point's index and X/Y coordinates to a CSV file, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Define output file names
            const string workbookPath = "ShapeConnectionPoints.xlsx";
            const string csvPath = "ConnectionPoints.csv";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Add a rectangle shape to the worksheet
                // Parameters: upper left row, top offset, upper left column, left offset, height (pixels), width (pixels)
                Shape rectangle = worksheet.Shapes.AddRectangle(2, 0, 2, 0, 100, 200);
                rectangle.AlternativeText = "Sample Rectangle";

                // 3. Retrieve the connection points of the shape
                // GetConnectionPoints returns a jagged array where each element is a float[2] = {X, Y}
                float[][] connectionPoints = rectangle.GetConnectionPoints();

                // 4. Write the connection points to a CSV file
                using (StreamWriter writer = new StreamWriter(csvPath, false))
                {
                    // Write header
                    writer.WriteLine("Index,X,Y");

                    // Write each point
                    for (int i = 0; i < connectionPoints.Length; i++)
                    {
                        float[] point = connectionPoints[i];
                        // Ensure the point array has exactly two elements
                        if (point == null || point.Length < 2)
                        {
                            Console.WriteLine($"Warning: Connection point at index {i} is invalid.");
                            continue;
                        }

                        // Format with invariant culture to guarantee '.' as decimal separator
                        string line = string.Format(System.Globalization.CultureInfo.InvariantCulture,
                                                    "{0},{1},{2}",
                                                    i,
                                                    point[0],
                                                    point[1]);
                        writer.WriteLine(line);
                    }
                }

                // 5. Save the workbook (optional, just to demonstrate the shape exists in a file)
                workbook.Save(workbookPath, SaveFormat.Xlsx);

                Console.WriteLine($"Shape added and connection points exported to \"{csvPath}\".");
                Console.WriteLine($"Workbook saved as \"{workbookPath}\".");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors
                Console.Error.WriteLine("An error occurred while processing the shape connection points:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
