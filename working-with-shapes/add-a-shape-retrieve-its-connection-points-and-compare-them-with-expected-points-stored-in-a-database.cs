// Title: Create a rectangle shape in Aspose.Cells, extract its connection points, and validate them against stored reference points in C#
// Common Searches: how to add a rectangle shape and retrieve its connection points using Aspose.Cells for .NET | c# compare shape connection points from Aspose.Cells with values saved in a text file | validate shape geometry in an Excel workbook with a tolerance using Aspose.Cells | retrieve shape connection points and check them against expected points in C# | store expected shape points in a file and verify actual points with Aspose.Cells
// Tags: add rectangle shape Aspose.Cells | get shape connection points Aspose.Cells | compare shape points with tolerance C# | store shape points in text file | validate shape geometry Aspose.Cells

using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeConnectionPointsDemo
{
    // The example creates a new Workbook, adds a rectangle shape to the first worksheet, obtains its connection points via GetConnectionPoints(), writes those points to a text file as reference data if the file is missing, reads the expected points back, and compares each actual point to the expected one using a 0.001 tolerance, reporting mismatches before saving the workbook as an XLSX file.
    class Program
    {
        // Tolerance for floating‑point comparison
        private const float Tolerance = 0.001f;

        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and add a rectangle shape
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Add a rectangle shape (row, column, top offset, left offset, height, width)
                Shape shape = worksheet.Shapes.AddRectangle(2, 2, 0, 0, 100, 200);
                shape.Name = "DemoRectangle";

                // Retrieve the connection points of the shape
                float[][] actualPoints = shape.GetConnectionPoints();

                Console.WriteLine("Actual connection points retrieved from the shape:");
                for (int i = 0; i < actualPoints.Length; i++)
                {
                    Console.WriteLine($"  Point {i + 1}: X = {actualPoints[i][0]}, Y = {actualPoints[i][1]}");
                }

                // -----------------------------------------------------------------
                // 2. Prepare a simple file‑based storage for expected points
                // -----------------------------------------------------------------
                string dataFolder = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Data");
                Directory.CreateDirectory(dataFolder);
                string pointsFile = Path.Combine(dataFolder, $"{shape.Name}_points.txt");

                // If the file does not exist, create it with the current points as the expected values
                if (!File.Exists(pointsFile))
                {
                    try
                    {
                        InsertExpectedPoints(pointsFile, actualPoints);
                        Console.WriteLine("Inserted expected points into the new file storage.");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Failed to write expected points: {ex.Message}");
                    }
                }

                // -----------------------------------------------------------------
                // 3. Retrieve expected points for the current shape
                // -----------------------------------------------------------------
                List<float[]> expectedPoints = LoadExpectedPoints(pointsFile);

                if (expectedPoints.Count != actualPoints.Length)
                {
                    Console.WriteLine($"Mismatch in number of points: expected {expectedPoints.Count}, actual {actualPoints.Length}");
                }
                else
                {
                    // -----------------------------------------------------------------
                    // 4. Compare each point with tolerance
                    // -----------------------------------------------------------------
                    bool allMatch = true;
                    for (int i = 0; i < actualPoints.Length; i++)
                    {
                        float expX = expectedPoints[i][0];
                        float expY = expectedPoints[i][1];
                        float actX = actualPoints[i][0];
                        float actY = actualPoints[i][1];

                        bool xMatch = Math.Abs(expX - actX) <= Tolerance;
                        bool yMatch = Math.Abs(expY - actY) <= Tolerance;

                        if (!xMatch || !yMatch)
                        {
                            allMatch = false;
                            Console.WriteLine($"Point {i + 1} differs. Expected (X={expX}, Y={expY}) vs Actual (X={actX}, Y={actY})");
                        }
                    }

                    Console.WriteLine(allMatch
                        ? "All connection points match the expected values."
                        : "Some connection points do not match the expected values.");
                }

                // -----------------------------------------------------------------
                // 5. Save the workbook (optional, just to demonstrate persistence)
                // -----------------------------------------------------------------
                string outputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "ShapeWithConnectionPoints.xlsx");
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static void InsertExpectedPoints(string filePath, float[][] points)
        {
            using (StreamWriter writer = new StreamWriter(filePath, false))
            {
                for (int i = 0; i < points.Length; i++)
                {
                    writer.WriteLine($"{i},{points[i][0]},{points[i][1]}");
                }
            }
        }

        /// <summary>
        /// Loads expected connection points from the text file.
        /// Returns a list where each element is a float[2] array {X, Y}.
        /// </summary>
        private static List<float[]> LoadExpectedPoints(string filePath)
        {
            List<float[]> points = new List<float[]>();

            if (!File.Exists(filePath))
                return points; // empty list if file missing

            try
            {
                using (StreamReader reader = new StreamReader(filePath))
                {
                    string line;
                    while ((line = reader.ReadLine()) != null)
                    {
                        // Expected format: index,x,y
                        string[] parts = line.Split(',');
                        if (parts.Length == 3 &&
                            float.TryParse(parts[1], out float x) &&
                            float.TryParse(parts[2], out float y))
                        {
                            points.Add(new float[] { x, y });
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to read expected points: {ex.Message}");
            }

            return points;
        }
    }
}
