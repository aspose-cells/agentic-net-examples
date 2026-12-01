// Title: Compare and detect changes in Excel shape geometry by analyzing Shape.Path data with Aspose.Cells for .NET
// Common Searches: how to capture and compare shape path segments in an Excel workbook using Aspose.Cells C# | detect modifications to custom geometry of a shape in Aspose.Cells .NET | retrieve Shape.Path collection and identify differences after editing with Aspose.Cells | compare original and modified shape geometry in C# Aspose.Cells example | track changes to ShapeAdjustValues and PathSegments in an Excel worksheet using Aspose.Cells
// Tags: Aspose.Cells Shape.Path data extraction | C# shape geometry change detection | Aspose.Cells custom shape path comparison | modify ShapeAdjustValues Aspose.Cells | replace ShapePath segments .NET

using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapePathComparisonDemo
{
    // The sample loads or creates an Excel workbook, obtains the first shape, extracts its custom geometry via the Shape.Path collection, modifies the shape (adjust values, replace path segments, or change AutoShapeType), re‑extracts the path data, compares the before and after collections line‑by‑line to highlight differences, outputs the results, and saves the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the workbook that will be used for the demo.
                // If the file does not exist we will create a new workbook with a sample shape.
                const string workbookPath = "ShapeDemo.xlsx";

                // Load or create workbook
                Workbook workbook = LoadOrCreateWorkbook(workbookPath);

                // Get the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Get (or create) a shape to work with
                Shape shape = GetOrCreateShape(worksheet);

                // Capture the original geometry path data
                List<string> originalPathData = CaptureShapePathData(shape);

                Console.WriteLine("=== Original Shape Path Data ===");
                PrintPathData(originalPathData);

                // -----------------------------------------------------------------
                // MODIFY THE SHAPE GEOMETRY
                // -----------------------------------------------------------------
                ModifyShapeGeometry(shape);

                // Capture the geometry after modification
                List<string> modifiedPathData = CaptureShapePathData(shape);

                Console.WriteLine("\n=== Modified Shape Path Data ===");
                PrintPathData(modifiedPathData);

                // Compare the two collections and report differences
                Console.WriteLine("\n=== Geometry Change Detection ===");
                ComparePathData(originalPathData, modifiedPathData);

                // Save the workbook so the changes are persisted
                workbook.Save(workbookPath);
                Console.WriteLine($"\nWorkbook saved to \"{Path.GetFullPath(workbookPath)}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }

        private static Workbook LoadOrCreateWorkbook(string path)
        {
            if (File.Exists(path))
            {
                try
                {
                    return new Workbook(path);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook \"{path}\": {ex.Message}");
                    Console.WriteLine("A new workbook will be created instead.");
                }
            }

            // Create a new workbook with a default shape
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            // Add a rectangle auto‑shape (parameters: type, upper left row, upper left column, top, left, height, width)
            ws.Shapes.AddAutoShape(AutoShapeType.Rectangle, 2, 2, 100, 100, 200, 100);
            wb.Save(path);
            Console.WriteLine($"Created new workbook \"{path}\" with a sample rectangle shape.");
            return wb;
        }

        private static Shape GetOrCreateShape(Worksheet ws)
        {
            if (ws.Shapes.Count > 0)
            {
                return ws.Shapes[0];
            }

            // No shapes present – add a simple oval shape (Ellipse is not a valid AutoShapeType)
            Shape newShape = ws.Shapes.AddAutoShape(AutoShapeType.Oval, 5, 5, 150, 150, 120, 80);
            Console.WriteLine("Added a new oval shape because the worksheet contained no shapes.");
            return newShape;
        }

        /// <summary>
        /// Captures a textual representation of all path segments belonging to a shape.
        /// </summary>
        private static List<string> CaptureShapePathData(Shape shape)
        {
            var data = new List<string>();

            // The Paths collection holds all custom geometry paths for the shape.
            ShapePathCollection paths = shape.Paths;
            if (paths == null || paths.Count == 0)
            {
                data.Add("[No custom geometry paths]");
                return data;
            }

            for (int i = 0; i < paths.Count; i++)
            {
                ShapePath path = paths[i];
                data.Add($"Path #{i} (WidthPixel={path.WidthPixel}, HeightPixel={path.HeightPixel})");

                // Each path consists of a collection of segment objects.
                ShapeSegmentPathCollection segments = path.PathSegments;
                for (int j = 0; j < segments.Count; j++)
                {
                    var segment = segments[j];
                    // Build a simple description using reflection.
                    string segmentDesc = BuildSegmentDescription(segment);
                    data.Add($"  Segment {j}: {segmentDesc}");
                }
            }

            return data;
        }

        /// <summary>
        /// Uses reflection to create a readable description of a ShapeSegmentPath instance.
        /// </summary>
        private static string BuildSegmentDescription(ShapeSegmentPath segment)
        {
            // The segment type (MoveTo, LineTo, ArcTo, CubicBezierTo, Close, etc.)
            string type = segment.Type.ToString();

            // Gather public instance properties that are of numeric type (float, double, int, long)
            var numericProps = new List<string>();
            PropertyInfo[] props = segment.GetType().GetProperties(BindingFlags.Instance | BindingFlags.Public);
            foreach (var prop in props)
            {
                if (prop.CanRead &&
                    (prop.PropertyType == typeof(float) ||
                     prop.PropertyType == typeof(double) ||
                     prop.PropertyType == typeof(int) ||
                     prop.PropertyType == typeof(long)))
                {
                    try
                    {
                        object value = prop.GetValue(segment);
                        numericProps.Add($"{prop.Name}={value}");
                    }
                    catch
                    {
                        // Ignore any property that throws.
                    }
                }
            }

            string details = numericProps.Count > 0 ? string.Join(", ", numericProps) : "no numeric data";
            return $"{type} ({details})";
        }

        /// <summary>
        /// Demonstrates a simple geometry modification.
        /// </summary>
        private static void ModifyShapeGeometry(Shape shape)
        {
            // Example 1: Adjust the first guide value if the shape supports it.
            Geometry geometry = shape.Geometry;
            if (geometry != null && geometry.ShapeAdjustValues.Count > 0)
            {
                // Change the first adjust value to a different number.
                geometry.ShapeAdjustValues[0].Value = 0.5f;
                Console.WriteLine("Modified first ShapeAdjustValue to 0.5.");
                return;
            }

            // Example 2: If there are no adjust values, manipulate the path directly.
            ShapePathCollection paths = shape.Paths;
            if (paths != null && paths.Count > 0)
            {
                // Take the first path and replace its segments with a rectangle.
                ShapePath firstPath = paths[0];
                firstPath.MoveTo(0, 0);
                firstPath.LineTo(3000, 0);
                firstPath.LineTo(3000, 2000);
                firstPath.LineTo(0, 2000);
                firstPath.Close();
                Console.WriteLine("Replaced first path with a new rectangle via PathSegments.");
                return;
            }

            // If the shape has no custom geometry at all, switch its AutoShapeType.
            shape.AutoShapeType = AutoShapeType.RoundedRectangle;
            Console.WriteLine("Changed shape AutoShapeType to RoundedRectangle as a fallback modification.");
        }

        /// <summary>
        /// Prints a list of strings to the console.
        /// </summary>
        private static void PrintPathData(List<string> data)
        {
            foreach (var line in data)
            {
                Console.WriteLine(line);
            }
        }

        /// <summary>
        /// Compares two path data collections and reports any differences.
        /// </summary>
        private static void ComparePathData(List<string> before, List<string> after)
        {
            int max = Math.Max(before.Count, after.Count);
            bool anyDifference = false;

            for (int i = 0; i < max; i++)
            {
                string beforeLine = i < before.Count ? before[i] : "[Missing]";
                string afterLine = i < after.Count ? after[i] : "[Missing]";

                if (!string.Equals(beforeLine, afterLine, StringComparison.Ordinal))
                {
                    anyDifference = true;
                    Console.WriteLine($"Difference at line {i + 1}:");
                    Console.WriteLine($"  BEFORE: {beforeLine}");
                    Console.WriteLine($"  AFTER : {afterLine}");
                }
            }

            if (!anyDifference)
            {
                Console.WriteLine("No differences detected – the geometry remained unchanged.");
            }
        }
    }
}
