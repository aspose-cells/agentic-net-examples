using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ResetShapeTextFormatting
{
    class Program
    {
        /// <summary>
        /// Resets all shape text formatting properties to their defaults.
        /// </summary>
        /// <param name="args">
        /// args[0] (optional) – Path to the source workbook. If omitted, a demo workbook with formatted shapes is created.
        /// args[1] (optional) – Path where the resulting workbook will be saved. If omitted, "Result.xlsx" is used.
        /// </param>
        static void Main(string[] args)
        {
            string sourcePath = args.Length > 0 ? args[0] : string.Empty;
            string resultPath = args.Length > 1 ? args[1] : "Result.xlsx";

            Workbook workbook = null;

            try
            {
                if (!string.IsNullOrWhiteSpace(sourcePath))
                {
                    // Ensure the source file exists before loading
                    if (!File.Exists(sourcePath))
                    {
                        Console.WriteLine($"Source file \"{sourcePath}\" not found. Creating a demo workbook instead.");
                        workbook = CreateDemoWorkbook();
                    }
                    else
                    {
                        // Load an existing workbook
                        workbook = new Workbook(sourcePath);
                        Console.WriteLine($"Loaded workbook from \"{sourcePath}\".");
                    }
                }
                else
                {
                    // Create a demo workbook with a few shapes that have custom text formatting
                    workbook = CreateDemoWorkbook();
                    Console.WriteLine("Created demo workbook with formatted shapes.");
                }

                // Iterate through all worksheets and their shapes
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    ShapeCollection shapes = sheet.Shapes;
                    for (int i = 0; i < shapes.Count; i++)
                    {
                        Shape shape = shapes[i];

                        // Only shapes that support text (most auto shapes) have a Font property
                        if (shape.Font != null)
                        {
                            ResetShapeFont(shape.Font);
                            Console.WriteLine($"Reset text formatting for shape #{i} on sheet \"{sheet.Name}\".");
                        }
                    }
                }

                // Save the modified workbook
                workbook.Save(resultPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{resultPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <summary>
        /// Resets a shape's Font object to default values.
        /// </summary>
        /// <param name="font">The Font object to reset.</param>
        private static void ResetShapeFont(Font font)
        {
            // Default values are based on typical Excel defaults
            font.Name = "Calibri";
            font.Size = 11;
            font.IsBold = false;
            font.IsItalic = false;
            font.Underline = FontUnderlineType.None;
            font.Color = System.Drawing.Color.Black;
            font.IsStrikeout = false;
            font.IsSuperscript = false;
            font.IsSubscript = false;
        }

        /// <summary>
        /// Creates a workbook containing a few shapes with custom text formatting.
        /// This method is used when no source file is supplied.
        /// </summary>
        /// <returns>A Workbook instance with sample shapes.</returns>
        private static Workbook CreateDemoWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Add a rectangle shape with custom font settings
            Shape rect = ws.Shapes.AddRectangle(2, 0, 2, 0, 150, 80);
            rect.Text = "Rectangle Shape";
            rect.Font.Name = "Calibri";
            rect.Font.Size = 14;
            rect.Font.IsBold = true;
            rect.Font.Color = System.Drawing.Color.DarkBlue;

            // Add an oval shape with different formatting
            Shape oval = ws.Shapes.AddOval(5, 0, 2, 0, 120, 70);
            oval.Text = "Oval Shape";
            oval.Font.Name = "Times New Roman";
            oval.Font.Size = 12;
            oval.Font.IsItalic = true;
            oval.Font.Color = System.Drawing.Color.Maroon;

            // Add a textbox (which also inherits from Shape) with its own formatting
            int txtBoxIndex = ws.TextBoxes.Add(1, 1, 200, 60);
            TextBox txtBox = ws.TextBoxes[txtBoxIndex];
            txtBox.Text = "Sample TextBox";
            txtBox.Font.Name = "Verdana";
            txtBox.Font.Size = 10;
            txtBox.Font.Underline = FontUnderlineType.Single;
            txtBox.Font.Color = System.Drawing.Color.Green;

            return wb;
        }
    }
}