// Title: Export NotPrimitive auto‑shape geometry to XML using Aspose.Cells for .NET (C#)
// Common Searches: aspnet export notprimitive shape geometry to xml with aspose.cells | c# write custom shape path data to xml using Aspose.Cells | extract custom geometry of an auto shape from a workbook as xml Aspose.Cells | save shape path segments from an Excel file to xml in C# | serialize Aspose.Cells custom shape geometry to xml for external analysis
// Tags: Aspose.Cells custom geometry XML export | NotPrimitive auto shape serialization C# | shape path segment extraction Aspose.Cells | custom rectangle geometry Aspose.Cells | XML writer for shape geometry .NET

using System;
using System.Xml;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ExportShapeGeometry
{
    // The example creates a workbook, adds a NotPrimitive auto shape with custom rectangle geometry, iterates over shapes that contain CustomGeometry, and writes each shape's name, type, and its path segments to an indented XML file using XmlWriter, then saves the workbook for verification.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to output XML file
            const string outputXmlPath = "shapeGeometry.xml";

            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // ------------------------------------------------------------
            // 1. Add a non‑primitive auto shape (custom geometry)
            // ------------------------------------------------------------
            // AutoShapeType.NotPrimitive creates a shape whose geometry can be edited.
            // Parameters: column, row, upperLeftPixelX, upperLeftPixelY, widthPixel, heightPixel
            Shape shape = worksheet.Shapes.AddAutoShape(
                AutoShapeType.NotPrimitive,
                1, // column
                0, // row
                10, // upper left X (pixels)
                10, // upper left Y (pixels)
                400, // width (pixels)
                400  // height (pixels)
            );

            shape.Name = "CustomShape";

            // ------------------------------------------------------------
            // 2. Build custom geometry (a simple rectangle)
            // ------------------------------------------------------------
            // Cast the generic Geometry to CustomGeometry to access the Paths collection
            CustomGeometry customGeometry = (CustomGeometry)shape.Geometry;
            ShapePathCollection paths = customGeometry.Paths;

            // Create a new path (the collection is initially empty)
            int pathIndex = paths.Add();
            ShapePath path = paths[pathIndex];

            // Define rectangle corners (coordinates are in EMU units; 1 pixel = 9525 EMU)
            const float emuPerPixel = 9525f;
            float left = 0;
            float top = 0;
            float right = 200 * emuPerPixel;
            float bottom = 100 * emuPerPixel;

            // Build the rectangle path
            path.MoveTo(left, top);
            path.LineTo(right, top);
            path.LineTo(right, bottom);
            path.LineTo(left, bottom);
            path.Close();

            // ------------------------------------------------------------
            // 3. Export the geometry to XML
            // ------------------------------------------------------------
            try
            {
                using (XmlWriter writer = XmlWriter.Create(outputXmlPath, new XmlWriterSettings { Indent = true }))
                {
                    writer.WriteStartDocument();
                    writer.WriteStartElement("Shapes");

                    // Export each shape that has custom geometry
                    foreach (Shape s in worksheet.Shapes)
                    {
                        // Only process shapes that have a CustomGeometry (i.e., NotPrimitive)
                        if (s.Geometry is CustomGeometry cg)
                        {
                            writer.WriteStartElement("Shape");
                            writer.WriteAttributeString("Name", s.Name ?? string.Empty);
                            writer.WriteAttributeString("AutoShapeType", s.AutoShapeType.ToString());

                            ShapePathCollection spc = cg.Paths;
                            for (int i = 0; i < spc.Count; i++)
                            {
                                ShapePath sp = spc[i];
                                writer.WriteStartElement("Path");
                                writer.WriteAttributeString("Index", i.ToString());

                                // Each ShapePath contains a collection of segments
                                // The PathSegments property returns a ShapeSegmentPathCollection
                                // Each segment implements IShapeSegmentPath (internal), but we can
                                // inspect its type via the ToString() method for a readable output.
                                foreach (var segment in sp.PathSegments)
                                {
                                    // The concrete segment types are internal, so we rely on ToString()
                                    // which returns a string like "MoveTo(0,0)" or "LineTo(10000,0)".
                                    // We'll parse the method name and parameters for a clean XML.
                                    string segString = segment.ToString(); // e.g., "MoveTo(0,0)"
                                    int parenIdx = segString.IndexOf('(');
                                    if (parenIdx > 0)
                                    {
                                        string segType = segString.Substring(0, parenIdx);
                                        string parameters = segString.Substring(parenIdx + 1).TrimEnd(')');

                                        writer.WriteStartElement("Segment");
                                        writer.WriteAttributeString("Type", segType);

                                        // Split parameters by comma and write as attributes if possible
                                        string[] parts = parameters.Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries);
                                        if (parts.Length == 2 &&
                                            float.TryParse(parts[0], out float x) &&
                                            float.TryParse(parts[1], out float y))
                                        {
                                            writer.WriteAttributeString("X", x.ToString());
                                            writer.WriteAttributeString("Y", y.ToString());
                                        }
                                        else if (parts.Length == 4 &&
                                            float.TryParse(parts[0], out float x1) &&
                                            float.TryParse(parts[1], out float y1) &&
                                            float.TryParse(parts[2], out float x2) &&
                                            float.TryParse(parts[3], out float y2))
                                        {
                                            // For ArcTo which has four parameters
                                            writer.WriteAttributeString("X1", x1.ToString());
                                            writer.WriteAttributeString("Y1", y1.ToString());
                                            writer.WriteAttributeString("X2", x2.ToString());
                                            writer.WriteAttributeString("Y2", y2.ToString());
                                        }
                                        // For commands without parameters (e.g., Close) we just write the type.
                                        writer.WriteEndElement(); // Segment
                                    }
                                    else
                                    {
                                        // Fallback: write raw string
                                        writer.WriteElementString("Segment", segString);
                                    }
                                }

                                writer.WriteEndElement(); // Path
                            }

                            writer.WriteEndElement(); // Shape
                        }
                    }

                    writer.WriteEndElement(); // Shapes
                    writer.WriteEndDocument();
                }

                Console.WriteLine($"Shape geometry exported successfully to '{outputXmlPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error exporting shape geometry: {ex.Message}");
            }

            // Optional: Save the workbook to verify the shape exists
            try
            {
                workbook.Save("CustomShapeDemo.xlsx");
                Console.WriteLine("Workbook with custom shape saved as 'CustomShapeDemo.xlsx'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
            }
        }
    }
}
