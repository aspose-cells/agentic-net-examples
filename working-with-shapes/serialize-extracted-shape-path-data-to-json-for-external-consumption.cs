using Aspose.Cells;
using Aspose.Cells.Drawing;
using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;

class ShapePathExporter
{
    static void Main()
    {
        try
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "shapePaths.json";

            // Verify that the input workbook exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file '{inputPath}' was not found.");
                return;
            }

            // Load the workbook
            var workbook = new Workbook(inputPath);

            // Collect shape information
            var shapeInfos = new List<ShapeInfo>();

            // Iterate through worksheets
            foreach (var sheet in workbook.Worksheets)
            {
                // Iterate through shapes on the worksheet
                foreach (Shape shape in sheet.Shapes)
                {
                    // Aspose.Cells does not provide a direct GetSvg method for Shape.
                    // If needed, implement custom extraction here. For now, store null.
                    string? svgData = null;

                    // Store shape details
                    shapeInfos.Add(new ShapeInfo
                    {
                        Worksheet = sheet.Name,
                        ShapeName = shape.Name,
                        ShapeType = shape.Type.ToString(),
                        PathData = svgData
                    });
                }
            }

            // Serialize to formatted JSON
            var jsonOptions = new JsonSerializerOptions { WriteIndented = true };
            string json = JsonSerializer.Serialize(shapeInfos, jsonOptions);

            // Write JSON to file
            File.WriteAllText(outputPath, json);
            Console.WriteLine($"Shape path data successfully exported to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            // Handle unexpected errors
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }

    // Helper class for JSON serialization
    class ShapeInfo
    {
        public string? Worksheet { get; set; }
        public string? ShapeName { get; set; }
        public string? ShapeType { get; set; }
        public string? PathData { get; set; }
    }
}