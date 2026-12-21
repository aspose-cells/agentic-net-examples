// Title: C# example: Serialize Aspose.Cells GroupShape and its child shapes to JSON for persistence
// Common Searches: how to export a GroupShape with its child shapes to JSON using Aspose.Cells in C# | Aspose.Cells C# serialize grouped shapes hierarchy to a JSON file | save shape properties and children of a GroupShape as JSON with Aspose.Cells | C# code to convert an Aspose.Cells GroupShape to JSON for later loading | Aspose.Cells group shape JSON serialization example for .NET developers
// Tags: Aspose.Cells group shape JSON serialization | C# Aspose.Cells shape hierarchy export | serialize GroupShape to JSON with System.Text.Json | export grouped shapes properties Aspose.Cells | persist shape hierarchy Aspose.Cells workbook

using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using System.Text.Json.Serialization;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace GroupShapeJsonExport
{
    // DTO for a generic shape (base properties we want to persist)
    // The sample creates a workbook, adds two rectangle shapes, groups them into a GroupShape, maps the group and its child shapes to custom DTO classes (GroupShapeInfo and ShapeInfo), and uses System.Text.Json with enum conversion to serialize the hierarchy to an indented JSON file. It also saves the workbook to verify the grouped shapes.
    public class ShapeInfo
    {
        public string Type { get; set; } = string.Empty;               // e.g., "Rectangle", "Oval"
        public string Name { get; set; } = string.Empty;
        public string AlternativeText { get; set; } = string.Empty;
        public AutoShapeType? AutoShapeType { get; set; }
        public double Top { get; set; }
        public double Left { get; set; }
        public double Height { get; set; }
        public double Width { get; set; }
        public bool HasLine { get; set; }
        public bool IsHidden { get; set; }
        public bool IsLockAspectRatio { get; set; }
        public bool Shadow { get; set; }
        public string Text { get; set; } = string.Empty;
    }

    // DTO for a group shape, which contains child shapes
    public class GroupShapeInfo : ShapeInfo
    {
        public List<ShapeInfo> Children { get; set; } = new List<ShapeInfo>();
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook and add some shapes
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                ShapeCollection shapes = sheet.Shapes;

                // Add two rectangle shapes
                Shape rect1 = shapes.AddRectangle(2, 0, 2, 0, 80, 120);
                rect1.Name = "Rect1";
                rect1.AlternativeText = "First rectangle";
                rect1.Text = "Rect 1";

                Shape rect2 = shapes.AddRectangle(5, 0, 5, 0, 100, 150);
                rect2.Name = "Rect2";
                rect2.AlternativeText = "Second rectangle";
                rect2.Text = "Rect 2";

                // -----------------------------------------------------------------
                // 2. Group the shapes
                // -----------------------------------------------------------------
                GroupShape group = shapes.Group(new Shape[] { rect1, rect2 });
                group.Name = "MyGroup";
                group.AlternativeText = "Group of two rectangles";

                // -----------------------------------------------------------------
                // 3. Build DTO hierarchy for JSON serialization
                // -----------------------------------------------------------------
                GroupShapeInfo groupInfo = new GroupShapeInfo
                {
                    Type = "GroupShape",
                    Name = group.Name,
                    AlternativeText = group.AlternativeText,
                    Top = group.Top,
                    Left = group.Left,
                    Height = group.Height,
                    Width = group.Width,
                    HasLine = group.HasLine,
                    IsHidden = group.IsHidden,
                    IsLockAspectRatio = group.IsAspectRatioLocked,
                    Shadow = false, // Shape does not expose a Shadow property; default to false
                    Text = group.Text ?? string.Empty
                };

                // Helper to map a Shape to ShapeInfo
                ShapeInfo MapShape(Shape s)
                {
                    return new ShapeInfo
                    {
                        Type = s.GetType().Name,
                        Name = s.Name,
                        AlternativeText = s.AlternativeText,
                        AutoShapeType = s.AutoShapeType,
                        Top = s.Top,
                        Left = s.Left,
                        Height = s.Height,
                        Width = s.Width,
                        HasLine = s.HasLine,
                        IsHidden = s.IsHidden,
                        IsLockAspectRatio = s.IsAspectRatioLocked,
                        Shadow = false, // Shape does not have a Shadow property
                        Text = s.Text ?? string.Empty
                    };
                }

                // Add the original rectangles as children in the DTO
                groupInfo.Children.Add(MapShape(rect1));
                groupInfo.Children.Add(MapShape(rect2));

                // -----------------------------------------------------------------
                // 4. Serialize to JSON
                // -----------------------------------------------------------------
                var jsonOptions = new JsonSerializerOptions
                {
                    WriteIndented = true,
                    Converters = { new JsonStringEnumConverter() }
                };

                string json = JsonSerializer.Serialize(groupInfo, jsonOptions);

                // Write JSON to file
                string outputPath = Path.Combine(Environment.CurrentDirectory, "groupshape.json");
                File.WriteAllText(outputPath, json);
                Console.WriteLine($"GroupShape JSON saved to: {outputPath}");

                // -----------------------------------------------------------------
                // 5. (Optional) Save the workbook to verify the group exists
                // -----------------------------------------------------------------
                string workbookPath = Path.Combine(Environment.CurrentDirectory, "GroupedShapes.xlsx");
                workbook.Save(workbookPath);
                Console.WriteLine($"Workbook with grouped shapes saved to: {workbookPath}");
            }
            catch (Exception ex)
            {
                // Output full exception details for debugging
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.ToString());
            }
        }
    }
}
