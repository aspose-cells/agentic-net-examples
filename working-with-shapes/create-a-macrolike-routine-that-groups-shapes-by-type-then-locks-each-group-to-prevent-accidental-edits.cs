using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeGroupingAndLocking
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Paths for input and output workbooks
                const string inputPath = "input.xlsx";
                const string outputPath = "GroupedLockedShapes.xlsx";

                Workbook workbook;

                // Load existing workbook if present; otherwise create a sample workbook
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];

                    // Add sample shapes of different types
                    ws.Shapes.AddRectangle(2, 0, 2, 0, 80, 120);
                    ws.Shapes.AddRectangle(6, 0, 2, 0, 60, 100);
                    ws.Shapes.AddOval(12, 0, 2, 0, 70, 70);
                    ws.Shapes.AddOval(18, 0, 2, 0, 50, 50);
                    ws.Shapes.AddTextBox(24, 0, 2, 0, 90, 150);
                    ws.Shapes.AddTextBox(30, 0, 2, 0, 80, 130);

                    workbook.Save(inputPath);
                }

                // Work with the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];
                ShapeCollection shapes = worksheet.Shapes;

                // Group shapes by their MsoDrawingType
                var shapesByType = new Dictionary<MsoDrawingType, List<Shape>>();

                for (int i = 0; i < shapes.Count; i++)
                {
                    Shape shape = shapes[i];
                    MsoDrawingType type = shape.MsoDrawingType; // Correct property

                    if (!shapesByType.ContainsKey(type))
                        shapesByType[type] = new List<Shape>();

                    shapesByType[type].Add(shape);
                }

                // Store created groups for later locking
                var createdGroups = new List<GroupShape>();

                // Create groups for each type that has more than one shape
                foreach (KeyValuePair<MsoDrawingType, List<Shape>> kvp in shapesByType)
                {
                    List<Shape> sameTypeShapes = kvp.Value;
                    if (sameTypeShapes.Count < 2)
                        continue; // Nothing to group

                    Shape[] shapeArray = sameTypeShapes.ToArray();
                    GroupShape group = shapes.Group(shapeArray);
                    if (group != null)
                    {
                        group.Name = $"Group_{kvp.Key}";
                        createdGroups.Add(group);
                    }
                }

                // Lock each group to prevent editing when the worksheet is protected
                foreach (GroupShape group in createdGroups)
                {
                    group.IsLocked = true;
                    // Optionally hide the group: group.IsHidden = true;
                }

                // Protect the worksheet for objects
                worksheet.Protect(ProtectionType.Objects);

                // Save the result
                workbook.Save(outputPath);
                Console.WriteLine($"Processing complete. Output saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}