// Title: Export rectangle shape connection points to JSON using Aspose.Cells for .NET
// Common Searches: how to retrieve connection points of a shape in Aspose.Cells C# | save shape connection points as JSON file with Aspose.Cells | Aspose.Cells get rectangle shape connection points and export to JSON | C# Aspose.Cells export shape geometry to JSON | extract shape connection points from Excel worksheet using Aspose.Cells
// Tags: Aspose.Cells GetConnectionPoints method | export shape connection points to JSON | add rectangle shape to worksheet using Aspose.Cells | serialize connection points list in C# | write JSON file from Excel shape data

using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeConnectionPointsExport
{
    // The example creates a new workbook, adds a rectangle shape to the first worksheet, retrieves its connection points via GetConnectionPoints, maps each point to a simple object with index, X and Y coordinates, serializes the collection to indented JSON, and writes the result to a connectionPoints.json file in the application directory.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Add a rectangle shape to the worksheet.
                // Parameters: upper left row, upper left column, top offset, left offset, height, width
                // Using row 2, column 2 (zero‑based), no offset, height 100px, width 200px.
                Shape shape = worksheet.Shapes.AddRectangle(2, 2, 0, 0, 100, 200);

                // 3. Retrieve the connection points of the shape.
                // GetConnectionPoints returns float[][] where each inner array is [X, Y].
                float[][] rawPoints = shape.GetConnectionPoints();

                // 4. Transform the raw points into a serializable structure.
                var points = new List<ConnectionPoint>();
                for (int i = 0; i < rawPoints.Length; i++)
                {
                    // Guard against malformed inner arrays.
                    if (rawPoints[i] != null && rawPoints[i].Length >= 2)
                    {
                        points.Add(new ConnectionPoint
                        {
                            Index = i,
                            X = rawPoints[i][0],
                            Y = rawPoints[i][1]
                        });
                    }
                }

                // 5. Serialize the points list to JSON.
                var jsonOptions = new JsonSerializerOptions
                {
                    WriteIndented = true
                };
                string json = JsonSerializer.Serialize(points, jsonOptions);

                // 6. Write the JSON to a file.
                string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "connectionPoints.json");
                File.WriteAllText(outputPath, json);

                Console.WriteLine($"Connection points exported successfully to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        // Helper class representing a single connection point.
        private class ConnectionPoint
        {
            public int Index { get; set; }
            public float X { get; set; }
            public float Y { get; set; }
        }
    }
}
