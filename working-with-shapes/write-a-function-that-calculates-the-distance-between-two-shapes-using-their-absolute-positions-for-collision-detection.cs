using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeDistanceDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "shapes.xlsx";

            // Verify that the input file exists to avoid FileNotFoundException.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);
                Worksheet sheet = workbook.Worksheets[0];

                // Ensure there are at least two shapes.
                if (sheet.Shapes.Count < 2)
                {
                    Console.WriteLine("The worksheet must contain at least two shapes for distance calculation.");
                    return;
                }

                // Get the first two shapes.
                Shape shape1 = sheet.Shapes[0];
                Shape shape2 = sheet.Shapes[1];

                // Calculate the Euclidean distance between the shapes using absolute positions.
                double distance = CalculateDistanceBetweenShapes(shape1, shape2);
                Console.WriteLine($"Distance between shape \"{shape1.Name}\" and shape \"{shape2.Name}\": {distance:F2} pixels");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }

        /// <summary>
        /// Calculates the Euclidean distance (in pixels) between two shapes based on their absolute top‑left positions.
        /// </summary>
        /// <param name="s1">First shape.</param>
        /// <param name="s2">Second shape.</param>
        /// <returns>Distance in pixels.</returns>
        private static double CalculateDistanceBetweenShapes(Shape s1, Shape s2)
        {
            // Get absolute top‑left coordinates for each shape.
            (double x1, double y1) = GetAbsoluteTopLeftPosition(s1);
            (double x2, double y2) = GetAbsoluteTopLeftPosition(s2);

            // Euclidean distance.
            double dx = x2 - x1;
            double dy = y2 - y1;
            return Math.Sqrt(dx * dx + dy * dy);
        }

        /// <summary>
        /// Returns the absolute top‑left pixel coordinates of a shape.
        /// </summary>
        /// <param name="shape">The shape whose position is required.</param>
        /// <returns>Tuple (X, Y) in pixels.</returns>
        private static (double X, double Y) GetAbsoluteTopLeftPosition(Shape shape)
        {
            try
            {
                // GetActualBox returns {x, y, width, height} in pixels.
                float[] box = shape.GetActualBox();
                if (box == null || box.Length < 2)
                    throw new InvalidOperationException("Unable to retrieve shape position.");

                return (box[0], box[1]);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to get position for shape \"{shape.Name}\": {ex.Message}");
                return (0, 0);
            }
        }
    }
}