// Title: How to retrieve absolute positions of all shapes on an Excel worksheet and sort them by Y‑coordinate using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells get shape TopToCorner value from worksheet | sort Excel worksheet shapes by vertical position using Aspose.Cells | list shape names and coordinates in a workbook with Aspose.Cells .NET | retrieve shape identifiers and Y coordinate in Aspose.Cells C# example | order shapes on Excel sheet by Y axis with Aspose.Cells API
// Tags: Aspose.Cells shape position extraction | C# sort shapes by vertical offset | Excel worksheet shape enumeration Aspose.Cells | retrieve shape TopToCorner Aspose.Cells | order shapes by Y coordinate .NET

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapePositionSorter
{
    // The sample loads a workbook supplied via the command line, accesses the first worksheet, iterates through its ShapeCollection, captures each shape's TopToCorner (Y) and LeftToCorner (X) values, sorts the shapes in ascending Y order, and prints a ranked list that includes a readable identifier (Name, AlternativeText, AutoShapeType, or fallback index) along with the Y and X coordinates.
    class Program
    {
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args == null || args.Length == 0)
            {
                Console.WriteLine("Usage: ShapePositionSorter <path-to-workbook.xlsx>");
                return;
            }

            string workbookPath = args[0];

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: File not found – \"{workbookPath}\"");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);

                // Use the first worksheet (index 0). Adjust if needed.
                Worksheet worksheet = workbook.Worksheets[0];
                Console.WriteLine($"Processing worksheet: \"{worksheet.Name}\"");

                // Retrieve the shape collection
                ShapeCollection shapes = worksheet.Shapes;

                if (shapes == null || shapes.Count == 0)
                {
                    Console.WriteLine("No shapes found on the worksheet.");
                    return;
                }

                // Build a list of shape information (shape reference + its Y coordinate)
                var shapeInfoList = new List<(Shape shape, int topY)>();

                for (int i = 0; i < shapes.Count; i++)
                {
                    Shape shape = shapes[i];

                    // TopToCorner gives the vertical offset from the worksheet's top border (in pixels)
                    int topY = shape.TopToCorner;

                    shapeInfoList.Add((shape, topY));
                }

                // Sort the list by the Y coordinate (ascending)
                var sortedShapes = shapeInfoList.OrderBy(item => item.topY).ToList();

                // Output the sorted order
                Console.WriteLine("\nShapes sorted by Y coordinate (TopToCorner):");
                Console.WriteLine("------------------------------------------------------------");
                Console.WriteLine("{0,5} | {1,-30} | {2,8} | {3,8}", "Rank", "Shape Identifier", "TopY", "LeftX");
                Console.WriteLine("------------------------------------------------------------");

                for (int rank = 0; rank < sortedShapes.Count; rank++)
                {
                    Shape shape = sortedShapes[rank].shape;
                    int topY = sortedShapes[rank].topY;
                    int leftX = shape.LeftToCorner;

                    // Try to obtain a readable identifier: Name > AlternativeText > AutoShapeType > Index
                    string identifier = GetShapeIdentifier(shape, rank);

                    Console.WriteLine("{0,5} | {1,-30} | {2,8} | {3,8}", rank + 1, identifier, topY, leftX);
                }

                Console.WriteLine("------------------------------------------------------------");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred while processing the workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Generates a human‑readable identifier for a shape.
        /// Preference order: Name, AlternativeText, AutoShapeType, fallback to index.
        /// </summary>
        /// <param name="shape">The shape instance.</param>
        /// <param name="fallbackIndex">Zero‑based index used if no other identifier is available.</param>
        /// <returns>A string that identifies the shape.</returns>
        private static string GetShapeIdentifier(Shape shape, int fallbackIndex)
        {
            // The Shape class exposes a Name property (inherited from Aspose.Cells.Drawing.ShapeBase).
            // If the property is not available in the referenced version, the code will still compile
            // because the property is part of the public API. If at runtime it returns null/empty,
            // we fall back to other fields.
            try
            {
                if (!string.IsNullOrEmpty(shape.Name))
                {
                    return shape.Name;
                }
            }
            catch
            {
                // Ignored – property may not exist in older versions.
            }

            if (!string.IsNullOrEmpty(shape.AlternativeText))
            {
                return shape.AlternativeText;
            }

            // AutoShapeType provides an enum describing the shape type (e.g., Rectangle, Oval).
            try
            {
                return shape.AutoShapeType.ToString();
            }
            catch
            {
                // Ignored – property may not be set.
            }

            // Final fallback: use the shape's index within the collection.
            return $"Shape_{fallbackIndex}";
        }
    }
}
