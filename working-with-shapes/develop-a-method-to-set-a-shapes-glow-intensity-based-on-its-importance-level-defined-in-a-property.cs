// Title: How to set a shape's glow intensity by importance level using Aspose.Cells for .NET (C#)
// Common Searches: c# set glow effect on Excel shape using Aspose.Cells | adjust shape glow size and transparency based on importance level in Aspose.Cells | how to apply conditional glow to rectangle shapes with Aspose.Cells .NET | Aspose.Cells example for setting yellow glow on shapes | change shape glow intensity programmatically in C# workbook
// Tags: glow intensity control Aspose.Cells | conditional shape glow size C# | set shape glow color Aspose.Cells | adjust glow transparency Aspose.Cells | importance based styling for Excel shapes

using System;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using System.Drawing;

namespace ShapeGlowDemo
{
    // The sample defines a SetGlowByImportance method that receives an Aspose.Cells.Drawing.Shape and an importance string (Low, Medium, High). It accesses the shape's read‑only Glow property, assigns a yellow glow color, and sets the glow's Size and Transparency values according to the importance level. The Main routine creates a workbook, adds three rectangle shapes with different importance tags, applies the glow settings via the helper method, and saves the workbook as ShapeGlowByImportance.xlsx.
    class Program
    {
        /// <param name="shape">The Aspose.Cells.Drawing.Shape to modify.</param>
        /// <param name="importance">Importance level string (Low, Medium, High).</param>
        private static void SetGlowByImportance(Shape shape, string importance)
        {
            if (shape == null) throw new ArgumentNullException(nameof(shape));
            if (string.IsNullOrWhiteSpace(importance)) return;

            // Access the GlowEffect object (read‑only property, but its members are writable)
            GlowEffect glow = shape.Glow;
            if (glow == null) return; // safety check

            // Default color for all glows
            CellsColor glowColor = shape.Worksheet.Workbook.CreateCellsColor();
            glowColor.Color = Color.Yellow;
            glow.Color = glowColor;

            switch (importance.Trim().ToLowerInvariant())
            {
                case "low":
                    glow.Size = 5;               // radius in points
                    glow.Transparency = 0.3;     // 30% transparent
                    break;
                case "medium":
                    glow.Size = 10;
                    glow.Transparency = 0.2;
                    break;
                case "high":
                    glow.Size = 20;
                    glow.Transparency = 0.1;
                    break;
                default:
                    // Unknown importance – do not modify glow
                    break;
            }
        }

        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Prepare a list of shapes together with their importance levels
            var shapeInfo = new List<(Shape shape, string importance)>();

            // Add three rectangle shapes
            Shape rectLow = sheet.Shapes.AddRectangle(1, 0, 1, 0, 100, 80);
            rectLow.Name = "RectLow";
            shapeInfo.Add((rectLow, "Low"));

            Shape rectMedium = sheet.Shapes.AddRectangle(2, 0, 2, 0, 100, 80);
            rectMedium.Name = "RectMedium";
            shapeInfo.Add((rectMedium, "Medium"));

            Shape rectHigh = sheet.Shapes.AddRectangle(3, 0, 3, 0, 100, 80);
            rectHigh.Name = "RectHigh";
            shapeInfo.Add((rectHigh, "High"));

            // Apply glow based on importance
            foreach (var (shape, importance) in shapeInfo)
            {
                try
                {
                    SetGlowByImportance(shape, importance);
                    Console.WriteLine($"Applied {importance} glow to shape '{shape.Name}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error applying glow to shape '{shape?.Name}': {ex.Message}");
                }
            }

            // Save the workbook
            string outputPath = "ShapeGlowByImportance.xlsx";
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}
