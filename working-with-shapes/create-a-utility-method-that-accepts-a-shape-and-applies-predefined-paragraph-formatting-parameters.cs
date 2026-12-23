using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsUtilities
{
    public static class ShapeFormattingHelper
    {
        /// <param name="shape">The shape whose text will be formatted.</param>
        public static void ApplyParagraphFormatting(Shape shape)
        {
            if (shape == null)
                throw new ArgumentNullException(nameof(shape));

            // Center align the text inside the shape
            shape.TextHorizontalAlignment = TextAlignmentType.Center;

            // Apply font formatting using the correct Font property
            Font font = shape.Font;
            font.Name = "Arial";
            font.Size = 12;
            font.IsBold = true;
            font.Color = Color.Blue;

            // Note: Aspose.Cells Shape does not expose paragraph‑level properties
            // such as indent, space before/after. Those are omitted here.
        }
    }

    public class Example
    {
        public static void Main()
        {
            try
            {
                const string inputPath = "Input.xlsx";
                const string outputPath = "Output.xlsx";

                Workbook workbook;

                // Load existing workbook if it exists; otherwise create a new one
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    workbook = new Workbook();
                }

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // Add a rectangle shape (or retrieve an existing one)
                Shape shape = sheet.Shapes.AddShape(MsoDrawingType.Rectangle, 1, 1, 0, 0, 200, 100);
                shape.Text = "Sample Text";

                // Apply the predefined formatting
                ShapeFormattingHelper.ApplyParagraphFormatting(shape);

                // Save the workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}