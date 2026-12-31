using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeMetadataExport
{
    // Simple POCO to hold shape information that will be serialized to JSON
    public class ShapeInfo
    {
        public string WorksheetName { get; set; } = string.Empty;
        public string ShapeName { get; set; } = string.Empty;
        public string ShapeType { get; set; } = string.Empty;

        // Position (row/column are zero‑based as used by Aspose.Cells)
        public int UpperLeftRow { get; set; }
        public int UpperLeftColumn { get; set; }
        public int UpperLeftRowOffset { get; set; }      // in pixels
        public int UpperLeftColumnOffset { get; set; }   // in pixels

        // Size
        public double Width { get; set; }   // in pixels
        public double Height { get; set; }  // in pixels

        // Visual effects
        public double RotationAngle { get; set; }
        public int ZOrderPosition { get; set; }

        // Fill (only solid fill is captured here)
        public string? FillColor { get; set; }   // ARGB hex string, null if not solid

        // Line
        public double LineWeight { get; set; }          // in points
        public string LineDashStyle { get; set; } = string.Empty; // enum name
        public string? LineColor { get; set; }           // ARGB hex string, null if not set
    }

    class Program
    {
        static void Main(string[] args)
        {
            const string inputFile = "shapes.xlsx";
            const string outputFile = "shapes_metadata.json";

            // Verify that the input workbook exists.
            if (!File.Exists(inputFile))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputFile}\" not found.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputFile);

                // List that will hold metadata for all shapes in the workbook.
                List<ShapeInfo> allShapes = new List<ShapeInfo>();

                // Iterate through each worksheet.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    ShapeCollection shapes = sheet.Shapes;

                    foreach (Shape shape in shapes)
                    {
                        try
                        {
                            // Some Shape properties (offsets) are exposed as pixel values in newer API versions.
                            // Fallback to 0 if the properties are unavailable.
                            int rowOffset = 0;
                            int colOffset = 0;

                            // UpperLeftRowOffsetPixels / UpperLeftColumnOffsetPixels are the current API names.
                            // Use reflection to avoid compile‑time errors on older versions.
                            var rowOffsetProp = shape.GetType().GetProperty("UpperLeftRowOffsetPixels");
                            var colOffsetProp = shape.GetType().GetProperty("UpperLeftColumnOffsetPixels");
                            if (rowOffsetProp != null && colOffsetProp != null)
                            {
                                rowOffset = (int)rowOffsetProp.GetValue(shape)!;
                                colOffset = (int)colOffsetProp.GetValue(shape)!;
                            }

                            // Line color may not be available in some versions; handle gracefully.
                            string? lineColorHex = null;
                            var lineColorProp = shape.Line.GetType().GetProperty("Color");
                            if (lineColorProp != null)
                            {
                                var lineColor = (Color)lineColorProp.GetValue(shape.Line)!;
                                if (lineColor != Color.Empty)
                                    lineColorHex = ColorToArgbHex(lineColor);
                            }

                            ShapeInfo info = new ShapeInfo
                            {
                                WorksheetName = sheet.Name,
                                ShapeName = shape.Name,
                                ShapeType = shape.AutoShapeType.ToString(),

                                UpperLeftRow = shape.UpperLeftRow,
                                UpperLeftColumn = shape.UpperLeftColumn,
                                UpperLeftRowOffset = rowOffset,
                                UpperLeftColumnOffset = colOffset,

                                Width = shape.Width,
                                Height = shape.Height,

                                RotationAngle = shape.RotationAngle,
                                ZOrderPosition = shape.ZOrderPosition,

                                // Fill – capture only solid fill color.
                                FillColor = shape.Fill.FillType == FillType.Solid
                                    ? ColorToArgbHex(shape.Fill.SolidFill.Color)
                                    : null,

                                // Line – weight, dash style and color (if available).
                                LineWeight = shape.Line.Weight,
                                LineDashStyle = shape.Line.DashStyle.ToString(),
                                LineColor = lineColorHex
                            };

                            allShapes.Add(info);
                        }
                        catch (Exception shapeEx)
                        {
                            // Log shape‑specific errors but continue processing other shapes.
                            Console.Error.WriteLine($"Failed to process shape \"{shape.Name}\" on sheet \"{sheet.Name}\": {shapeEx.Message}");
                        }
                    }
                }

                // Serialize the list to JSON with indentation for readability.
                JsonSerializerOptions options = new JsonSerializerOptions
                {
                    WriteIndented = true
                };
                string json = JsonSerializer.Serialize(allShapes, options);

                // Write JSON to the output file.
                File.WriteAllText(outputFile, json);
                Console.WriteLine($"Shape metadata successfully exported to \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                // Any unexpected exception is reported to the console.
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        // Helper method to convert System.Drawing.Color to ARGB hex string (e.g., "#FF00FF00").
        private static string ColorToArgbHex(Color color)
        {
            return $"#{color.A:X2}{color.R:X2}{color.G:X2}{color.B:X2}";
        }
    }
}