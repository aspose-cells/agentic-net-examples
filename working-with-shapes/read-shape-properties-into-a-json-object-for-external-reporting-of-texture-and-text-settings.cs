using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using System.Drawing;

namespace ShapePropertiesToJson
{
    // Simple POCO that will be serialized to JSON
    public class ShapeInfo
    {
        public string Worksheet { get; set; } = string.Empty;
        public int ShapeIndex { get; set; }
        public string Name { get; set; } = string.Empty;
        public string AlternativeText { get; set; } = string.Empty;
        public string Text { get; set; } = string.Empty;
        public string ShapeType { get; set; } = string.Empty;

        // Font related properties (if the shape supports text)
        public string? FontName { get; set; }
        public double? FontSize { get; set; }
        public string? FontColor { get; set; }
        public bool? IsBold { get; set; }
        public bool? IsItalic { get; set; }

        // Fill (texture) related properties
        public string? FillType { get; set; }
        public bool? HasTexture { get; set; }
        public string? TextureImageFile { get; set; } // saved temporary file name if texture exists
    }

    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputJsonPath = "shapes_report.json";

            // Ensure Aspose.Cells license is set if you have one.
            // License license = new License();
            // license.SetLicense("Aspose.Cells.lic");

            Workbook workbook;
            try
            {
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from '{inputPath}'.");
                }
                else
                {
                    // Create a sample workbook with a couple of shapes for demonstration
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "SampleSheet";

                    // Add a rectangle with text
                    Shape rect = ws.Shapes.AddShape(MsoDrawingType.Rectangle, 1, 1, 100, 100, 200, 80);
                    rect.Name = "MyRectangle";
                    rect.AlternativeText = "Sample rectangle shape";
                    rect.Text = "Hello Aspose!";
                    rect.Font.Name = "Arial";
                    rect.Font.Size = 14;
                    rect.Font.IsBold = true;
                    rect.Font.Color = Color.DarkBlue;
                    rect.Fill.FillType = FillType.Solid;
                    // Note: ForeColor setting omitted due to API differences across versions

                    // Add a picture shape (texture example)
                    Shape pic = ws.Shapes.AddShape(MsoDrawingType.Picture, 5, 5, 300, 150, 150, 150);
                    pic.Name = "MyPicture";
                    pic.AlternativeText = "Sample picture shape";
                    // Texture can be set here if an image file is available:
                    // pic.Fill.FillType = FillType.Texture;
                    // pic.Fill.TextureImage = Image.FromFile("texture.png");

                    workbook.Save(inputPath);
                    Console.WriteLine($"Sample workbook created at '{inputPath}'.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading or creating workbook: {ex.Message}");
                return;
            }

            // Collect shape information
            List<ShapeInfo> shapeInfos = new List<ShapeInfo>();
            int globalShapeIndex = 0;

            foreach (Worksheet ws in workbook.Worksheets)
            {
                for (int i = 0; i < ws.Shapes.Count; i++)
                {
                    Shape shape = ws.Shapes[i];
                    ShapeInfo info = new ShapeInfo
                    {
                        Worksheet = ws.Name,
                        ShapeIndex = globalShapeIndex++,
                        Name = shape.Name ?? string.Empty,
                        AlternativeText = shape.AlternativeText ?? string.Empty,
                        Text = shape.Text ?? string.Empty,
                        ShapeType = shape.Type.ToString()
                    };

                    // Font properties (only if the shape actually has a Font object)
                    try
                    {
                        info.FontName = shape.Font?.Name;
                        info.FontSize = shape.Font?.Size;
                        info.FontColor = shape.Font?.Color != null ? ColorToHex(shape.Font.Color) : null;
                        info.IsBold = shape.Font?.IsBold;
                        info.IsItalic = shape.Font?.IsItalic;
                    }
                    catch
                    {
                        // Some shape types (e.g., pictures) do not expose Font – ignore
                    }

                    // Fill / texture properties
                    try
                    {
                        info.FillType = shape.Fill?.FillType.ToString();

                        if (shape.Fill?.FillType == FillType.Texture)
                        {
                            info.HasTexture = true;
                            // Texture image extraction is not supported in this version; placeholder only
                            info.TextureImageFile = null;
                        }
                        else
                        {
                            info.HasTexture = false;
                        }
                    }
                    catch
                    {
                        // If Fill is not available for a particular shape, leave fields null
                    }

                    shapeInfos.Add(info);
                }
            }

            // Serialize to JSON with indentation for readability
            var jsonOptions = new JsonSerializerOptions
            {
                WriteIndented = true,
                Converters = { new System.Text.Json.Serialization.JsonStringEnumConverter() }
            };

            try
            {
                string json = JsonSerializer.Serialize(shapeInfos, jsonOptions);
                File.WriteAllText(outputJsonPath, json);
                Console.WriteLine($"Shape properties written to JSON file: {outputJsonPath}");

                // Optional: output JSON to console for quick verification
                Console.WriteLine("\n--- JSON Output ---");
                Console.WriteLine(json);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during JSON serialization or file write: {ex.Message}");
            }
        }

        // Helper to convert System.Drawing.Color to hex string (e.g., "#RRGGBB")
        private static string ColorToHex(Color color)
        {
            if (color.IsEmpty) return string.Empty;
            return $"#{color.R:X2}{color.G:X2}{color.B:X2}";
        }
    }
}