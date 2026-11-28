// Title: How to serialize an Aspose.Cells GroupShape and its child shapes to JSON in C#
// Common Searches: Aspose.Cells C# export grouped shapes hierarchy to JSON file | Save GroupShape properties and inner shapes as JSON using Aspose.Cells | C# code to persist Excel shape groups to JSON with Aspose.Cells | Export shape collection from Aspose.Cells workbook to JSON in .NET
// Tags: Aspose.Cells group shape JSON export | C# serialize Excel shape hierarchy | Aspose.Cells shape properties to JSON | grouped shapes persistence Aspose.Cells | System.Text.Json shape DTO Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace GroupShapeJsonSerialization
{
    // DTO for a generic shape
    // The example creates a workbook, adds a rectangle, oval, and textbox, groups them into a GroupShape, builds DTO objects (GroupShapeInfo and ShapeInfo) that capture the group's and each child's properties, serializes the DTO to an indented JSON string with System.Text.Json, writes the JSON to a file, and saves the workbook containing the grouped shapes.
    public class ShapeInfo
    {
        public string Name { get; set; }
        public string Type { get; set; }               // e.g., Rectangle, Oval, etc.
        public int UpperLeftRow { get; set; }
        public int UpperLeftColumn { get; set; }
        public int Top { get; set; }                    // pixel offset
        public int Left { get; set; }                   // pixel offset
        public int Height { get; set; }
        public int Width { get; set; }
        public string AlternativeText { get; set; }
        public string Text { get; set; }
    }

    // DTO for a group shape that contains child shapes
    public class GroupShapeInfo
    {
        public string Name { get; set; }
        public int UpperLeftRow { get; set; }
        public int UpperLeftColumn { get; set; }
        public int Top { get; set; }
        public int Left { get; set; }
        public int Height { get; set; }
        public int Width { get; set; }
        public string AlternativeText { get; set; }
        public string Text { get; set; }
        public List<ShapeInfo> Children { get; set; } = new List<ShapeInfo>();
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Path where the resulting JSON will be saved
            string jsonOutputPath = Path.Combine(Environment.CurrentDirectory, "GroupShape.json");

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Add a few shapes that we will later group
                //    Rectangle
                Shape rect = sheet.Shapes.AddRectangle(2, 0, 2, 0, 120, 80);
                rect.Name = "MyRectangle";
                rect.AlternativeText = "A sample rectangle";
                rect.Text = "Rect";

                //    Oval
                Shape oval = sheet.Shapes.AddOval(5, 0, 5, 0, 100, 100);
                oval.Name = "MyOval";
                oval.AlternativeText = "A sample oval";
                oval.Text = "Oval";

                //    TextBox
                Shape txtBox = sheet.Shapes.AddTextBox(8, 0, 8, 0, 150, 60);
                txtBox.Name = "MyTextBox";
                txtBox.AlternativeText = "A sample textbox";
                txtBox.Text = "Hello";

                // 3. Group the shapes
                Shape[] shapesToGroup = new Shape[] { rect, oval, txtBox };
                GroupShape groupShape = sheet.Shapes.Group(shapesToGroup);
                groupShape.Name = "MyGroupShape";
                groupShape.AlternativeText = "Group of three shapes";
                groupShape.Text = "Group";

                // 4. Build the DTO for serialization
                GroupShapeInfo groupInfo = new GroupShapeInfo
                {
                    Name = groupShape.Name,
                    UpperLeftRow = groupShape.UpperLeftRow,
                    UpperLeftColumn = groupShape.UpperLeftColumn,
                    Top = groupShape.Top,
                    Left = groupShape.Left,
                    Height = groupShape.Height,
                    Width = groupShape.Width,
                    AlternativeText = groupShape.AlternativeText,
                    Text = groupShape.Text
                };

                // Populate child shape information (using the original array)
                foreach (Shape child in shapesToGroup)
                {
                    ShapeInfo childInfo = new ShapeInfo
                    {
                        Name = child.Name,
                        Type = child.GetType().Name,
                        UpperLeftRow = child.UpperLeftRow,
                        UpperLeftColumn = child.UpperLeftColumn,
                        Top = child.Top,
                        Left = child.Left,
                        Height = child.Height,
                        Width = child.Width,
                        AlternativeText = child.AlternativeText,
                        Text = child.Text
                    };
                    groupInfo.Children.Add(childInfo);
                }

                // 5. Serialize to JSON using System.Text.Json
                JsonSerializerOptions options = new JsonSerializerOptions
                {
                    WriteIndented = true
                };
                string json = JsonSerializer.Serialize(groupInfo, options);

                // 6. Write JSON to file
                File.WriteAllText(jsonOutputPath, json);
                Console.WriteLine($"Group shape serialized to JSON at: {jsonOutputPath}");

                // Optional: Save the workbook to verify the group exists
                string workbookPath = Path.Combine(Environment.CurrentDirectory, "GroupedShapes.xlsx");
                workbook.Save(workbookPath);
                Console.WriteLine($"Workbook with grouped shapes saved at: {workbookPath}");
            }
            catch (Exception ex)
            {
                // Do not hide failures – output the full exception details
                Console.Error.WriteLine("An error occurred during serialization:");
                Console.Error.WriteLine(ex.ToString());
            }
        }
    }
}
