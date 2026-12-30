using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using System.Text.Json.Serialization;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeControlExport
{
    // DTO to hold shape information
    public class ShapeInfo
    {
        public string WorksheetName { get; set; } = string.Empty;
        public string ShapeName { get; set; } = string.Empty;
        public string ShapeType { get; set; } = string.Empty;
        public double Top { get; set; }
        public double Left { get; set; }
        public double Width { get; set; }
        public double Height { get; set; }
        public string Text { get; set; } = string.Empty;

        // Optional control‑specific properties
        public bool? Checked { get; set; }
        public int? SelectedIndex { get; set; }
        public string? SelectedItem { get; set; }
        public string? Value { get; set; }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Input and output paths – adjust as needed
            string inputPath = "input.xlsx";
            string outputPath = "shapes.json";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                var allShapes = new List<ShapeInfo>();

                // Iterate through each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    foreach (Shape shape in sheet.Shapes)
                    {
                        try
                        {
                            ShapeInfo info = ExtractShapeInfo(sheet.Name, shape);
                            if (info != null)
                            {
                                allShapes.Add(info);
                            }
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Warning: Failed to process shape \"{shape.Name}\" on sheet \"{sheet.Name}\": {ex.Message}");
                        }
                    }
                }

                // Serialize the list to JSON with indentation for readability
                var jsonOptions = new JsonSerializerOptions
                {
                    WriteIndented = true,
                    Converters = { new JsonStringEnumConverter() }
                };

                string json = JsonSerializer.Serialize(allShapes, jsonOptions);
                File.WriteAllText(outputPath, json);
                Console.WriteLine($"Successfully exported {allShapes.Count} shape control(s) to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Extracts relevant properties from a shape if it represents a form control.
        /// Returns null for non‑control shapes.
        /// </summary>
        private static ShapeInfo? ExtractShapeInfo(string worksheetName, Shape shape)
        {
            // Base properties common to all shapes
            var info = new ShapeInfo
            {
                WorksheetName = worksheetName,
                ShapeName = shape.Name,
                ShapeType = shape.GetType().Name,
                Top = shape.Top,
                Left = shape.Left,
                Width = shape.Width,
                Height = shape.Height,
                Text = shape.Text ?? string.Empty
            };

            // Use reflection to obtain control‑specific members if they exist.
            Type shapeType = shape.GetType();

            // Checked (CheckBox, RadioButton)
            var checkedProp = shapeType.GetProperty("Checked");
            if (checkedProp != null && checkedProp.PropertyType == typeof(bool))
            {
                info.Checked = (bool?)checkedProp.GetValue(shape);
            }

            // SelectedIndex (ComboBox, ListBox)
            var selectedIndexProp = shapeType.GetProperty("SelectedIndex");
            if (selectedIndexProp != null && selectedIndexProp.PropertyType == typeof(int))
            {
                info.SelectedIndex = (int?)selectedIndexProp.GetValue(shape);
            }

            // SelectedItem (ComboBox, ListBox) – may be a method instead of a property
            var selectedItemProp = shapeType.GetProperty("SelectedItem");
            if (selectedItemProp != null && selectedItemProp.PropertyType == typeof(string))
            {
                info.SelectedItem = (string?)selectedItemProp.GetValue(shape);
            }
            else
            {
                var selectedItemMethod = shapeType.GetMethod("GetSelectedItem");
                if (selectedItemMethod != null && selectedItemMethod.ReturnType == typeof(string))
                {
                    info.SelectedItem = (string?)selectedItemMethod.Invoke(shape, null);
                }
            }

            // Value (EditBox / TextBox)
            var valueProp = shapeType.GetProperty("Value");
            if (valueProp != null && valueProp.PropertyType == typeof(string))
            {
                info.Value = (string?)valueProp.GetValue(shape);
            }

            // If the shape does not expose any of the optional members, it is still a valid entry.
            return info;
        }
    }
}