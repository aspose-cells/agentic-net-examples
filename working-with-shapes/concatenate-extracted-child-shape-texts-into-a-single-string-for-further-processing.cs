// Title: Recursively extract and concatenate text from grouped and nested shapes in an Excel workbook with Aspose.Cells for .NET
// Common Searches: c# extract text from grouped shapes in an Excel file using Aspose.Cells | how to concatenate alternative text of all worksheet shapes with Aspose.Cells .NET | recursive extraction of shape texts from nested GroupShape objects in Aspose.Cells | read textbox and shape AlternativeText property from Excel workbook in C# | combine multiple shape texts into a single string using Aspose.Cells
// Tags: Aspose.Cells grouped shape text extraction | recursive shape processing .NET | AlternativeText property Aspose.Cells | concatenate shape strings C# | nested GroupShape handling Excel

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeTextConcatenation
{
    // The example loads or creates an Excel workbook, adds rectangle and oval shapes, groups them, and then walks through the worksheet's ShapeCollection. It recursively visits GroupShape children, retrieves each shape's Text or AlternativeText, collects non‑empty values, joins them with spaces, and outputs the combined string.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the workbook. Change as needed.
            string workbookPath = "input.xlsx";

            Workbook workbook;
            if (File.Exists(workbookPath))
            {
                // Load existing workbook
                workbook = new Workbook(workbookPath);
                Console.WriteLine($"Loaded workbook from \"{workbookPath}\".");
            }
            else
            {
                // Create a new workbook with sample shapes for demonstration
                workbook = CreateSampleWorkbook();
                workbook.Save(workbookPath);
                Console.WriteLine($"Created sample workbook and saved to \"{workbookPath}\".");
            }

            // Extract and concatenate texts from child shapes
            string concatenatedText = ExtractAndConcatenateShapeTexts(workbook);
            Console.WriteLine("Concatenated Shape Texts:");
            Console.WriteLine(concatenatedText);
        }

        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ShapeCollection shapes = ws.Shapes;

            // Add first rectangle shape with text
            Shape rect = shapes.AddRectangle(1, 0, 1, 0, 100, 50);
            rect.AlternativeText = "Rectangle Text";

            // Add second oval shape with text
            Shape oval = shapes.AddOval(2, 0, 1, 60, 80, 40);
            oval.AlternativeText = "Oval Text";

            // Group the two shapes
            Shape[] itemsToGroup = new Shape[] { rect, oval };
            GroupShape group = shapes.Group(itemsToGroup);
            group.AlternativeText = "Group Container";

            return wb;
        }

        /// <summary>
        /// Traverses all shapes in the first worksheet, extracts text from child shapes
        /// (including those inside group shapes), and concatenates them into a single string.
        /// </summary>
        private static string ExtractAndConcatenateShapeTexts(Workbook workbook)
        {
            Worksheet ws = workbook.Worksheets[0];
            ShapeCollection shapes = ws.Shapes;

            List<string> texts = new List<string>();

            foreach (Shape shape in shapes)
            {
                // If the shape is a group, process its children recursively
                if (shape is GroupShape groupShape)
                {
                    ExtractTextsFromGroup(groupShape, texts);
                }
                else
                {
                    // For regular shapes, attempt to get its text
                    string txt = GetShapeText(shape);
                    if (!string.IsNullOrEmpty(txt))
                    {
                        texts.Add(txt);
                    }
                }
            }

            // Concatenate using a space separator (adjust as needed)
            return string.Join(" ", texts);
        }

        /// <summary>
        /// Recursively extracts text from a GroupShape and its nested children.
        /// </summary>
        private static void ExtractTextsFromGroup(GroupShape group, List<string> collector)
        {
            Shape[] childShapes = group.GetGroupedShapes();
            foreach (Shape child in childShapes)
            {
                if (child is GroupShape nestedGroup)
                {
                    // Recursively handle nested groups
                    ExtractTextsFromGroup(nestedGroup, collector);
                }
                else
                {
                    string txt = GetShapeText(child);
                    if (!string.IsNullOrEmpty(txt))
                    {
                        collector.Add(txt);
                    }
                }
            }
        }

        /// <summary>
        /// Retrieves the textual content of a shape. Aspose.Cells shapes expose text via
        /// the AlternativeText property for most shape types. Some shapes (e.g., TextBox)
        /// also have a Text property. This method checks both.
        /// </summary>
        private static string GetShapeText(Shape shape)
        {
            // Prefer the Text property if available (TextBox, etc.)
            try
            {
                // The Text property is defined in the base Shape class for shapes that support it.
                // Access via reflection to avoid compile‑time errors on versions where it may be absent.
                var textProp = shape.GetType().GetProperty("Text");
                if (textProp != null)
                {
                    var value = textProp.GetValue(shape) as string;
                    if (!string.IsNullOrEmpty(value))
                        return value;
                }
            }
            catch
            {
                // Ignore any reflection issues; fallback to AlternativeText.
            }

            // Fallback to AlternativeText which is always present.
            if (!string.IsNullOrEmpty(shape.AlternativeText))
                return shape.AlternativeText;

            return string.Empty;
        }
    }
}
