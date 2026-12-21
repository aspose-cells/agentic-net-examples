// Title: Validate rectangle AutoShape connection points against a JSON baseline using Aspose.Cells for .NET
// Common Searches: how to get connection points of an AutoShape using Aspose.Cells in C# | compare shape connection points with a JSON baseline in .NET | validate rectangle AutoShape points against expected values with Aspose.Cells | Aspose.Cells example for extracting shape connection points | C# code to check Excel shape connection points tolerance
// Tags: Aspose.Cells shape connection points extraction | C# rectangle AutoShape creation Aspose.Cells | JSON baseline comparison for Excel shape points | floating‑point tolerance validation Aspose.Cells | save workbook after shape validation Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeConnectionPointsValidator
{
    // The sample creates a new workbook, adds a rectangle AutoShape, extracts its connection points via GetConnectionPoints(), loads expected points from a JSON baseline file, compares the two sets with a small floating‑point tolerance, prints a detailed validation report, and saves the workbook for visual inspection.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths
            const string baselinePath = "baseline.json";
            const string outputWorkbook = "ShapeWithConnectionPoints.xlsx";

            try
            {
                // 1. Create a new workbook and add a rectangle shape
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Parameters: upper left row, upper left column, top offset, left offset, height, width
                // Adding a rectangle shape (AutoShapeType.Rectangle)
                Shape shape = worksheet.Shapes.AddAutoShape(
                    AutoShapeType.Rectangle,
                    2,          // top row
                    1,          // left column
                    0,          // top offset (pixels)
                    0,          // left offset (pixels)
                    100,        // height (pixels)
                    200);       // width (pixels)

                // 2. Retrieve connection points
                float[][] actualPoints = shape.GetConnectionPoints();

                // 3. Load baseline connection points from JSON schema
                List<float[]> baselinePoints = LoadBaseline(baselinePath);

                // 4. Compare actual points with baseline
                bool match = ComparePoints(actualPoints, baselinePoints, out string comparisonReport);

                // 5. Output results
                Console.WriteLine("=== Connection Points Validation ===");
                Console.WriteLine(comparisonReport);
                Console.WriteLine(match
                    ? "Result: All connection points match the baseline."
                    : "Result: Connection points do NOT match the baseline.");

                // 6. Save workbook for visual inspection (optional)
                workbook.Save(outputWorkbook);
                Console.WriteLine($"Workbook saved to \"{outputWorkbook}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        static List<float[]> LoadBaseline(string filePath)
        {
            if (!File.Exists(filePath))
                throw new FileNotFoundException($"Baseline JSON file not found at \"{filePath}\".");

            string jsonContent = File.ReadAllText(filePath);
            using JsonDocument doc = JsonDocument.Parse(jsonContent);
            JsonElement root = doc.RootElement;

            if (root.ValueKind != JsonValueKind.Array)
                throw new InvalidDataException("Baseline JSON must be an array of point objects.");

            var points = new List<float[]>();
            foreach (JsonElement element in root.EnumerateArray())
            {
                if (!element.TryGetProperty("X", out JsonElement xElem) ||
                    !element.TryGetProperty("Y", out JsonElement yElem))
                {
                    throw new InvalidDataException("Each point object must contain \"X\" and \"Y\" properties.");
                }

                float x = xElem.GetSingle();
                float y = yElem.GetSingle();
                points.Add(new float[] { x, y });
            }

            return points;
        }

        /// <summary>
        /// Compares the actual connection points with the baseline points.
        /// Returns true if they match within a tolerance; otherwise false.
        /// </summary>
        static bool ComparePoints(float[][] actual, List<float[]> baseline, out string report)
        {
            const float tolerance = 0.001f; // Acceptable difference due to floating‑point rounding
            var sb = new System.Text.StringBuilder();

            if (actual == null)
            {
                report = "Actual connection points are null.";
                return false;
            }

            if (actual.Length != baseline.Count)
            {
                sb.AppendLine($"Count mismatch: actual={actual.Length}, baseline={baseline.Count}.");
                report = sb.ToString();
                return false;
            }

            bool allMatch = true;
            for (int i = 0; i < actual.Length; i++)
            {
                float ax = actual[i][0];
                float ay = actual[i][1];
                float bx = baseline[i][0];
                float by = baseline[i][1];

                bool xMatch = Math.Abs(ax - bx) <= tolerance;
                bool yMatch = Math.Abs(ay - by) <= tolerance;

                sb.AppendLine($"Point {i + 1}: Actual (X={ax}, Y={ay}) | Expected (X={bx}, Y={by}) => " +
                              $"{(xMatch && yMatch ? "Match" : "Mismatch")}");

                if (!xMatch || !yMatch)
                    allMatch = false;
            }

            report = sb.ToString();
            return allMatch;
        }
    }
}
