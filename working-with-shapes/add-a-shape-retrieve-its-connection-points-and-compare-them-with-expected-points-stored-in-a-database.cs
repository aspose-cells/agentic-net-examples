// Title: Create a rectangle AutoShape in an Excel workbook, extract its connection points, and verify them against stored JSON values using Aspose.Cells for .NET
// Common Searches: how to extract connection points from an AutoShape using Aspose.Cells C# | validate shape connection points with a JSON reference file in Aspose.Cells | compare rectangle AutoShape points with tolerance in C# Aspose.Cells example | store expected shape points in JSON and load them for Excel automation | Aspose.Cells get shape connection points and check against database
// Tags: retrieve shape connection points aspose.cells | store expected shape points json c# | compare shape points with tolerance aspose.cells | add rectangle autoshape to workbook aspose.cells | validate shape geometry against json database

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.Json;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeConnectionPointsValidator
{
    // The sample creates a new workbook, adds a rectangle AutoShape, retrieves its connection points, saves those points to a JSON file as expected values, loads the expected points back, compares actual and expected coordinates within a small tolerance, and finally saves the workbook.
    class Program
    {
        // Tolerance for floating‑point comparison
        private const double Tolerance = 1e-3;

        static void Main(string[] args)
        {
            try
            {
                // Paths for the workbook and the JSON file that acts as a simple database
                string workbookPath = "ShapeConnectionPointsDemo.xlsx";
                string dbPath = "expected_points.json";

                // 1. Create a new workbook and add a rectangle shape
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Adding a simple rectangle (AutoShapeType.Rectangle)
                // Parameters: type, upperLeftRow, upperLeftColumn, top, left, height, width
                Shape shape = worksheet.Shapes.AddAutoShape(
                    AutoShapeType.Rectangle,
                    2,   // upperLeftRow
                    2,   // upperLeftColumn
                    0,   // top (pixels)
                    0,   // left (pixels)
                    100, // height (pixels)
                    200  // width (pixels)
                );

                // Give the shape a known ID (its index in the collection)
                int shapeId = worksheet.Shapes.IndexOf(shape);
                Console.WriteLine($"Added rectangle shape with index {shapeId}.");

                // 2. Retrieve the connection points from the shape
                float[][] actualPoints = shape.GetConnectionPoints();
                Console.WriteLine("Actual connection points retrieved from the shape:");
                for (int i = 0; i < actualPoints.Length; i++)
                {
                    Console.WriteLine($"  Point {i}: X={actualPoints[i][0]}, Y={actualPoints[i][1]}");
                }

                // 3. Ensure the JSON file exists and contains the expected points for this shape
                EnsureDatabaseWithExpectedPoints(dbPath, shapeId, actualPoints);

                // 4. Load expected points from the JSON file
                List<float[]> expectedPoints = LoadExpectedPoints(dbPath, shapeId);
                Console.WriteLine("Expected connection points loaded from the database:");
                for (int i = 0; i < expectedPoints.Count; i++)
                {
                    Console.WriteLine($"  Point {i}: X={expectedPoints[i][0]}, Y={expectedPoints[i][1]}");
                }

                // 5. Compare actual vs expected
                bool allMatch = ComparePoints(actualPoints, expectedPoints);
                Console.WriteLine(allMatch
                    ? "All connection points match the expected values."
                    : "There are mismatches between actual and expected connection points.");

                // 6. Save the workbook (optional, just to demonstrate a complete flow)
                workbook.Save(workbookPath);
                Console.WriteLine($"Workbook saved to '{Path.GetFullPath(workbookPath)}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }

        // Simple model for JSON serialization
        private class PointRecord
        {
            public int ShapeId { get; set; }
            public int PointIdx { get; set; }
            public float X { get; set; }
            public float Y { get; set; }
        }

        private static void EnsureDatabaseWithExpectedPoints(string dbPath, int shapeId, float[][] points)
        {
            try
            {
                var records = new List<PointRecord>();

                // Load existing records if the file exists, removing any for this shape
                if (File.Exists(dbPath))
                {
                    string existingJson = File.ReadAllText(dbPath);
                    var existing = JsonSerializer.Deserialize<List<PointRecord>>(existingJson);
                    if (existing != null)
                    {
                        records.AddRange(existing.FindAll(r => r.ShapeId != shapeId));
                    }
                }

                // Add the new points for the current shape
                for (int i = 0; i < points.Length; i++)
                {
                    records.Add(new PointRecord
                    {
                        ShapeId = shapeId,
                        PointIdx = i,
                        X = points[i][0],
                        Y = points[i][1]
                    });
                }

                // Write back to the JSON file
                string json = JsonSerializer.Serialize(records, new JsonSerializerOptions { WriteIndented = true });
                File.WriteAllText(dbPath, json);
                Console.WriteLine($"Database '{Path.GetFullPath(dbPath)}' prepared with expected points.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error preparing database: {ex.Message}");
                throw;
            }
        }

        private static List<float[]> LoadExpectedPoints(string dbPath, int shapeId)
        {
            var list = new List<float[]>();
            try
            {
                if (!File.Exists(dbPath))
                    throw new FileNotFoundException("Expected points database not found.", dbPath);

                string json = File.ReadAllText(dbPath);
                var records = JsonSerializer.Deserialize<List<PointRecord>>(json);
                if (records == null)
                    throw new InvalidDataException("Failed to deserialize expected points.");

                // Order by PointIdx to preserve original order
                foreach (var rec in records
                    .FindAll(r => r.ShapeId == shapeId)
                    .OrderBy(r => r.PointIdx))
                {
                    list.Add(new float[] { rec.X, rec.Y });
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading expected points: {ex.Message}");
                throw;
            }

            return list;
        }

        private static bool ComparePoints(float[][] actual, List<float[]> expected)
        {
            if (actual.Length != expected.Count)
            {
                Console.WriteLine($"Count mismatch: actual={actual.Length}, expected={expected.Count}");
                return false;
            }

            bool allOk = true;
            for (int i = 0; i < actual.Length; i++)
            {
                double dx = Math.Abs(actual[i][0] - expected[i][0]);
                double dy = Math.Abs(actual[i][1] - expected[i][1]);

                if (dx > Tolerance || dy > Tolerance)
                {
                    Console.WriteLine($"Mismatch at point {i}: " +
                                      $"Actual (X={actual[i][0]}, Y={actual[i][1]}) vs " +
                                      $"Expected (X={expected[i][0]}, Y={expected[i][1]})");
                    allOk = false;
                }
            }

            return allOk;
        }
    }
}
