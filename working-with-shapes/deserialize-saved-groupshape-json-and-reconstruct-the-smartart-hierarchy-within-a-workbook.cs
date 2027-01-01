using System;
using System.IO;
using System.Collections.Generic;
using System.Text.Json;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace GroupShapeJsonRebuilder
{
    // Represents a shape definition that can be deserialized from JSON.
    public class ShapeInfo
    {
        public string? Type { get; set; }               // "Rectangle", "Oval", "Group", etc.
        public double Left { get; set; }                // In pixels
        public double Top { get; set; }                 // In pixels
        public double Width { get; set; }               // In pixels
        public double Height { get; set; }              // In pixels
        public string? Text { get; set; }               // Optional text for the shape
        public bool IsSmartArt { get; set; }            // True if the shape originally was SmartArt
        public List<ShapeInfo>? Children { get; set; }  // For group shapes

        // Helper to determine if this node is a group container.
        public bool IsGroup => Children != null && Children.Count > 0;
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Path to the JSON file that contains the saved GroupShape definition.
            string jsonPath = args.Length > 0 ? args[0] : "groupshape.json";

            if (!File.Exists(jsonPath))
            {
                Console.WriteLine($"JSON file not found: {jsonPath}");
                return;
            }

            try
            {
                // Read and deserialize the JSON into a root ShapeInfo object.
                string jsonContent = File.ReadAllText(jsonPath);
                ShapeInfo? rootShape = JsonSerializer.Deserialize<ShapeInfo>(jsonContent, new JsonSerializerOptions
                {
                    PropertyNameCaseInsensitive = true
                });

                if (rootShape == null)
                {
                    Console.WriteLine("Failed to deserialize JSON. Root object is null.");
                    return;
                }

                // Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                ShapeCollection shapes = sheet.Shapes;

                // Recursively build the shape hierarchy.
                BuildShapeRecursive(shapes, rootShape, null);

                // Save the workbook with the reconstructed hierarchy.
                string outputPath = "SmartArtReconstructed.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Recursively creates shapes based on the supplied ShapeInfo.
        /// If a parentGroup is supplied, the created shapes are added to that group.
        /// </summary>
        /// <param name="shapes">The ShapeCollection of the worksheet.</param>
        /// <param name="info">The shape definition.</param>
        /// <param name="parentGroup">Optional parent GroupShape for nested groups.</param>
        private static void BuildShapeRecursive(ShapeCollection shapes, ShapeInfo info, GroupShape? parentGroup)
        {
            // Helper to add a basic shape (rectangle as default) and apply common properties.
            Shape AddBasicShape()
            {
                // Choose shape type based on the "Type" field; default to rectangle.
                Shape shape;
                int left = (int)info.Left;
                int top = (int)info.Top;
                int width = (int)info.Width;
                int height = (int)info.Height;

                switch (info.Type?.ToLower())
                {
                    case "oval":
                    case "ellipse":
                        shape = shapes.AddOval(0, 0, top, left, width, height);
                        break;
                    case "line":
                        // For a line we treat Left/Top as start point and add Width/Height as offsets.
                        shape = shapes.AddLine(0, 0, top, left, top + height, left + width);
                        break;
                    case "rectangle":
                    default:
                        shape = shapes.AddRectangle(0, 0, top, left, width, height);
                        break;
                }

                if (!string.IsNullOrEmpty(info.Text))
                {
                    shape.Text = info.Text;
                }

                // If the shape is originally a SmartArt, attempt conversion.
                if (info.IsSmartArt && shape.IsSmartArt)
                {
                    try
                    {
                        GroupShape smartArtGroup = shape.GetResultOfSmartArt();
                        if (smartArtGroup != null)
                        {
                            // Replace the original shape reference with the resulting group.
                            shape = smartArtGroup;
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Failed to convert SmartArt shape: {ex.Message}");
                    }
                }

                return shape;
            }

            if (info.IsGroup)
            {
                // First, create all child shapes without grouping them.
                List<Shape> childShapes = new List<Shape>();
                foreach (var childInfo in info.Children!)
                {
                    // Recursively create child shapes; they will be added to the worksheet's collection.
                    BuildShapeRecursive(shapes, childInfo, null);
                    // After creation, the last added shape is at shapes[shapes.Count - 1].
                    Shape created = shapes[shapes.Count - 1];
                    childShapes.Add(created);
                }

                // Group the collected child shapes.
                GroupShape group = shapes.Group(childShapes.ToArray());

                // Apply group-level properties if any (e.g., position).
                if (info.Left >= 0 && info.Top >= 0)
                {
                    group.Left = (int)info.Left;
                    group.Top = (int)info.Top;
                }

                // Nesting inside a parent group is not directly supported; omitted for brevity.
            }
            else
            {
                // Create a non-group shape.
                Shape shape = AddBasicShape();

                // Nesting inside a parent group is not directly supported; omitted for brevity.
                _ = shape; // Suppress unused variable warning.
            }
        }
    }
}