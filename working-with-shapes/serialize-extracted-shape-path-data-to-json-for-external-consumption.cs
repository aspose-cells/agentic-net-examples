// Title: Export Excel shape geometry paths to JSON using Aspose.Cells for .NET (C#)
// Common Searches: c# extract shape path data from an Excel workbook with Aspose.Cells | how to serialize Aspose.Cells ShapePathCollection to a JSON file | export auto shape geometry from Excel to JSON using System.Text.Json | retrieve shape path segments (type, points, radius) from worksheets with Aspose.Cells | write Excel shape information to external JSON for downstream processing
// Tags: export shape paths to JSON Aspose.Cells | extract shape geometry from Excel .NET | serialize ShapePathCollection with System.Text.Json | reflection based segment extraction Aspose.Cells | write Excel shape data to JSON file C#

using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapePathJsonExport
{
    // The example loads an Excel workbook with Aspose.Cells, iterates through each worksheet and its shapes, captures each shape's name, worksheet, AutoShapeType, and detailed geometry paths (segment type, points, radius, start and sweep angles) via reflection, and then serializes the collected information as an indented JSON array written to a specified output file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source Excel file. Change as needed.
            const string inputFile = "input.xlsx";
            // Path where the JSON output will be written.
            const string outputFile = "shapes.json";

            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Error: Input file \"{inputFile}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputFile);

                // Prepare a container for all extracted shape information.
                var workbookShapes = new List<Dictionary<string, object>>();

                // Iterate through each worksheet.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Iterate through each shape on the worksheet.
                    foreach (Shape shape in sheet.Shapes)
                    {
                        var shapeInfo = new Dictionary<string, object>
                        {
                            ["Worksheet"] = sheet.Name,
                            ["Name"] = shape.Name,
                            ["AutoShapeType"] = shape.AutoShapeType.ToString()
                        };

                        // Extract geometry paths if they exist.
                        var pathsInfo = new List<Dictionary<string, object>>();

                        // Shape.Paths returns a ShapePathCollection.
                        ShapePathCollection shapePaths = shape.Paths;
                        if (shapePaths != null && shapePaths.Count > 0)
                        {
                            foreach (ShapePath path in shapePaths)
                            {
                                var pathInfo = new Dictionary<string, object>();
                                var segmentsInfo = new List<Dictionary<string, object>>();

                                // Each ShapePath contains a collection of segment objects.
                                // The concrete type of a segment is internal, so we use reflection
                                // to read the public members that describe the segment.
                                foreach (object segment in path.PathSegments)
                                {
                                    var segmentDict = new Dictionary<string, object>();

                                    var segTypeProp = segment.GetType().GetProperty("Type");
                                    if (segTypeProp != null)
                                    {
                                        object segTypeVal = segTypeProp.GetValue(segment);
                                        segmentDict["Type"] = segTypeVal?.ToString();
                                    }

                                    // Many segment types expose a "Points" property (float[]).
                                    var pointsProp = segment.GetType().GetProperty("Points");
                                    if (pointsProp != null)
                                    {
                                        object pointsVal = pointsProp.GetValue(segment);
                                        // Serialize the points array as a simple list of numbers.
                                        if (pointsVal is Array arr)
                                        {
                                            var pointList = new List<float>();
                                            foreach (var item in arr)
                                            {
                                                if (item is float f)
                                                    pointList.Add(f);
                                            }
                                            segmentDict["Points"] = pointList;
                                        }
                                    }

                                    // Some segments expose a "Radius" property (for arcs).
                                    var radiusProp = segment.GetType().GetProperty("Radius");
                                    if (radiusProp != null)
                                    {
                                        object radiusVal = radiusProp.GetValue(segment);
                                        segmentDict["Radius"] = radiusVal;
                                    }

                                    // Some segments expose a "StartAngle" and "SweepAngle" (for arcs).
                                    var startAngleProp = segment.GetType().GetProperty("StartAngle");
                                    var sweepAngleProp = segment.GetType().GetProperty("SweepAngle");
                                    if (startAngleProp != null && sweepAngleProp != null)
                                    {
                                        segmentDict["StartAngle"] = startAngleProp.GetValue(segment);
                                        segmentDict["SweepAngle"] = sweepAngleProp.GetValue(segment);
                                    }

                                    segmentsInfo.Add(segmentDict);
                                }

                                pathInfo["Segments"] = segmentsInfo;
                                pathsInfo.Add(pathInfo);
                            }
                        }

                        shapeInfo["Paths"] = pathsInfo;
                        workbookShapes.Add(shapeInfo);
                    }
                }

                // Serialize the collected data to JSON with indentation.
                var jsonOptions = new JsonSerializerOptions
                {
                    WriteIndented = true
                };
                string json = JsonSerializer.Serialize(workbookShapes, jsonOptions);

                // Write JSON to the output file.
                File.WriteAllText(outputFile, json);
                Console.WriteLine($"Shape path data successfully exported to \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
