using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsShapePathExtractor
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the input workbook. Change as needed.
                const string inputFile = "input.xlsx";

                // Ensure the license is set if you have one.
                // License license = new License();
                // license.SetLicense("Aspose.Cells.lic");

                Workbook workbook;

                if (File.Exists(inputFile))
                {
                    // Load existing workbook
                    workbook = new Workbook(inputFile);
                    Console.WriteLine($"Loaded workbook \"{inputFile}\".");
                }
                else
                {
                    // Create a new workbook with a NotPrimitive shape for demonstration
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];

                    // Add a NotPrimitive auto shape (custom geometry)
                    Shape shape = ws.Shapes.AddAutoShape(
                        AutoShapeType.NotPrimitive, // non‑primitive shape
                        2,   // top row
                        0,   // top offset (pixels)
                        2,   // left column
                        0,   // left offset (pixels)
                        400, // width (pixels)
                        400  // height (pixels)
                    );

                    // Cast the geometry to CustomGeometry to be able to edit paths
                    CustomGeometry geometry = (CustomGeometry)shape.Geometry;

                    // Create a simple rectangular path (0,0)-(10000,0)-(10000,10000)-(0,10000)
                    ShapePathCollection paths = geometry.Paths;
                    int pathIdx = paths.Add();                     // add a new path
                    ShapePath path = paths[pathIdx];
                    path.MoveTo(0, 0);
                    path.LineTo(10000, 0);
                    path.LineTo(10000, 10000);
                    path.LineTo(0, 10000);
                    path.Close();

                    // Save the workbook so we have something to read later
                    workbook.Save(inputFile);
                    Console.WriteLine($"Created workbook \"{inputFile}\" with a NotPrimitive shape.");
                }

                // Work with the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                Console.WriteLine("\n--- Extracting Path Segment Points from Non‑Primitive Shapes ---\n");

                bool anyFound = false;

                foreach (Shape shape in worksheet.Shapes)
                {
                    // We are interested only in shapes whose geometry is custom (NotPrimitive)
                    if (shape.AutoShapeType != AutoShapeType.NotPrimitive)
                        continue;

                    anyFound = true;
                    Console.WriteLine($"Shape Name: {shape.Name}");
                    Console.WriteLine($"  AutoShapeType: {shape.AutoShapeType}");

                    // Geometry must be cast to CustomGeometry to access the Paths collection
                    if (!(shape.Geometry is CustomGeometry customGeometry))
                    {
                        Console.WriteLine("  Geometry is not CustomGeometry – cannot read paths.");
                        continue;
                    }

                    ShapePathCollection pathCollection = customGeometry.Paths;
                    Console.WriteLine($"  Number of Paths: {pathCollection.Count}");

                    for (int p = 0; p < pathCollection.Count; p++)
                    {
                        ShapePath path = pathCollection[p];
                        Console.WriteLine($"    Path #{p + 1}:");
                        Console.WriteLine($"      WidthPixel: {path.WidthPixel}, HeightPixel: {path.HeightPixel}");

                        // Each path consists of a collection of segment objects
                        ShapeSegmentPathCollection segmentCollection = path.PathSegments;
                        Console.WriteLine($"      Number of Segments: {segmentCollection.Count}");

                        for (int s = 0; s < segmentCollection.Count; s++)
                        {
                            try
                            {
                                var segment = segmentCollection[s];

                                // Segment type – using the class name as a fallback if the property is unavailable
                                string segType = segment.GetType().Name;

                                // Points are stored in a ShapePathPointCollection
                                var pointsCollection = segment.Points;

                                Console.Write($"        Segment #{s + 1}: Type = {segType}, Points = ");

                                if (pointsCollection == null || pointsCollection.Count == 0)
                                {
                                    Console.WriteLine("none");
                                }
                                else
                                {
                                    for (int i = 0; i < pointsCollection.Count; i++)
                                    {
                                        var pt = pointsCollection[i];
                                        // Use the non‑obsolete pixel properties
                                        Console.Write($"({pt.XPixel}, {pt.YPixel})");
                                        if (i < pointsCollection.Count - 1) Console.Write(", ");
                                    }
                                    Console.WriteLine();
                                }
                            }
                            catch (Exception segEx)
                            {
                                Console.WriteLine($"        Error processing segment #{s + 1}: {segEx.Message}");
                            }
                        }
                    }

                    Console.WriteLine(); // blank line between shapes
                }

                if (!anyFound)
                {
                    Console.WriteLine("No non‑primitive shapes were found in the worksheet.");
                }

                // Optionally, save any modifications (none in this demo)
                // workbook.Save("output.xlsx");

                Console.WriteLine("\nExtraction completed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}