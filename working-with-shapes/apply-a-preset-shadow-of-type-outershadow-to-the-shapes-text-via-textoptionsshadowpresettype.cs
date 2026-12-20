// Title: Apply an outer preset shadow to shape text using Aspose.Cells TextOptions in C#
// Common Searches: C# Aspose.Cells add outer shadow to rectangle shape text | How to set TextOptions.Shadow.PresetType for shape text in an Excel workbook | Example of customizing shadow color, transparency, blur and distance for shape text with Aspose.Cells | Apply OffsetBottom preset shadow to shape text using Aspose.Cells C# code | Set shape text shadow size and blur properties via TextOptions in Aspose.Cells
// Tags: Aspose.Cells TextOptions outer preset shadow | shape text shadow customization Aspose.Cells C# | set TextOptions.Shadow.PresetType OffsetBottom | Excel shape text shadow color transparency blur | apply outer shadow to shape text Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Drawing.Texts;

namespace ShapeTextShadowDemo
{
    // The example creates a new workbook, inserts a rectangle shape with text, accesses the shape's TextOptions, assigns an outer preset shadow (OffsetBottom), and customizes shadow color, transparency, size, blur, and distance before saving the file as an .xlsx workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Add a rectangle shape to the worksheet
                // Parameters: upperRow, upperColumn, lowerRow, lowerColumn, width, height
                Shape shape = worksheet.Shapes.AddRectangle(2, 0, 2, 0, 200, 100);
                shape.Text = "Text with Outer Shadow";

                // Access the TextOptions of the shape
                TextOptions textOptions = shape.TextOptions;

                // Apply an outer preset shadow to the text
                textOptions.Shadow.PresetType = PresetShadowType.OffsetBottom;

                // Customize additional shadow properties
                textOptions.Shadow.Color = workbook.CreateCellsColor();
                textOptions.Shadow.Color.Color = Color.DarkGray;
                textOptions.Shadow.Transparency = 0.3;   // 30% transparent
                textOptions.Shadow.Size = 0.8;           // Valid range: 0.0 – 2.0
                textOptions.Shadow.Blur = 20;           // Blur radius
                textOptions.Shadow.Distance = 6;        // Distance from the text

                // Save the workbook
                string outputPath = "ShapeTextShadowDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
