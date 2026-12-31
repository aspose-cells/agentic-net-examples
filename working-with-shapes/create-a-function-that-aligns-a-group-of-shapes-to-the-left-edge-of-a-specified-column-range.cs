using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AlignShapesDemo
{
    class Program
    {
        /// <summary>
        /// Aligns all shapes on the specified worksheet to the left edge of a column range.
        /// The left edge is taken from the first column of the range.
        /// </summary>
        /// <param name="worksheet">The worksheet containing the shapes.</param>
        /// <param name="startColumn">Zero‑based index of the first column in the range.</param>
        /// <param name="totalColumns">Number of columns in the range (unused for left alignment, but kept for API symmetry).</param>
        static void AlignShapesToColumnLeft(Worksheet worksheet, int startColumn, int totalColumns)
        {
            if (worksheet == null)
                throw new ArgumentNullException(nameof(worksheet));

            // Validate column indexes
            if (startColumn < 0 || startColumn >= worksheet.Cells.MaxColumn + 1)
                throw new ArgumentOutOfRangeException(nameof(startColumn), "Start column is out of worksheet bounds.");

            // Calculate the pixel position of the left edge of the start column
            int leftPixel = 0;
            for (int col = 0; col < startColumn; col++)
            {
                leftPixel += worksheet.Cells.GetColumnWidthPixel(col);
            }

            // Align each shape's left position while preserving its top position
            foreach (Shape shape in worksheet.Shapes)
            {
                shape.Left = leftPixel;
            }

            Console.WriteLine($"Aligned {worksheet.Shapes.Count} shape(s) to the left edge of column index {startColumn} (pixel position {leftPixel}).");
        }

        static void Main(string[] args)
        {
            // Determine input and output file paths.
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output_aligned.xlsx";

            // Column range to align to (example: columns B to D => startColumn = 1, totalColumns = 3)
            int startColumn = 1;   // B (zero‑based)
            int totalColumns = 3;  // B, C, D

            try
            {
                Workbook workbook;

                // Load existing workbook if it exists; otherwise create a new one.
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file '{inputPath}' not found. Creating a new workbook.");
                    workbook = new Workbook();
                }

                Worksheet worksheet = workbook.Worksheets[0]; // Work with the first worksheet

                // Ensure there is at least one shape; otherwise, add sample shapes.
                if (worksheet.Shapes.Count == 0)
                {
                    Console.WriteLine("No shapes found on the worksheet. Adding sample shapes for demonstration.");

                    // Rectangle shape
                    Shape rect = worksheet.Shapes.AddShape(MsoDrawingType.Rectangle, 5, 0, 5, 0, 100, 50);
                    rect.Placement = PlacementType.FreeFloating;
                    rect.Text = "Sample Rectangle";

                    // Oval shape (use Oval enum value)
                    Shape oval = worksheet.Shapes.AddShape(MsoDrawingType.Oval, 10, 2, 10, 2, 80, 40);
                    oval.Placement = PlacementType.FreeFloating;
                    oval.Text = "Sample Oval";
                }

                // Align all shapes to the left edge of the specified column range.
                AlignShapesToColumnLeft(worksheet, startColumn, totalColumns);

                // Save the modified workbook.
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}