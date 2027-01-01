using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeBoundaryAdjuster
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Ensure the input file exists; if not, create a sample workbook with shapes that exceed boundaries
            if (!File.Exists(inputPath))
            {
                CreateSampleWorkbook(inputPath);
                Console.WriteLine($"Sample workbook created at '{inputPath}'.");
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook '{inputPath}' loaded successfully.");

                // Process each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Console.WriteLine($"Processing worksheet: {sheet.Name}");

                    // Determine the visible data boundaries.
                    // MaxDataRow/MaxDataColumn return -1 when there is no data; in that case we fall back to a default size.
                    int maxDataRow = sheet.Cells.MaxDataRow;
                    int maxDataColumn = sheet.Cells.MaxDataColumn;

                    // If the sheet has no data, use a reasonable default (e.g., first 50 rows/columns)
                    if (maxDataRow < 0) maxDataRow = 49;
                    if (maxDataColumn < 0) maxDataColumn = 9;

                    Console.WriteLine($"Visible area – Last data row: {maxDataRow}, Last data column: {maxDataColumn}");

                    // Iterate through all shapes in the worksheet
                    ShapeCollection shapes = sheet.Shapes;
                    for (int i = 0; i < shapes.Count; i++)
                    {
                        Shape shape = shapes[i];
                        bool moved = false;

                        // Current position
                        int row = shape.UpperLeftRow;
                        int column = shape.UpperLeftColumn;

                        // Ensure the shape is not placed before the first row/column
                        if (row < 0)
                        {
                            shape.UpperLeftRow = 0;
                            moved = true;
                        }
                        if (column < 0)
                        {
                            shape.UpperLeftColumn = 0;
                            moved = true;
                        }

                        // If the shape's top‑left corner is beyond the visible data area, move it inside
                        if (shape.UpperLeftRow > maxDataRow)
                        {
                            shape.UpperLeftRow = maxDataRow;
                            moved = true;
                        }
                        if (shape.UpperLeftColumn > maxDataColumn)
                        {
                            shape.UpperLeftColumn = maxDataColumn;
                            moved = true;
                        }

                        // Optional: reset pixel offsets so the shape aligns exactly with the cell grid
                        if (moved)
                        {
                            shape.Top = 0;
                            shape.Left = 0;
                            Console.WriteLine($"Shape #{i} ('{shape.Name}') repositioned to Row={shape.UpperLeftRow}, Column={shape.UpperLeftColumn}.");
                        }
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved with adjusted shapes to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error processing workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a sample workbook containing shapes that intentionally exceed worksheet boundaries.
        /// This method is used only when the input file does not exist.
        /// </summary>
        /// <param name="path">File path where the workbook will be saved.</param>
        private static void CreateSampleWorkbook(string path)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate some data to define a visible area (rows 0‑4, columns 0‑3)
            ws.Cells["A1"].PutValue("Header");
            ws.Cells["A2"].PutValue(10);
            ws.Cells["B2"].PutValue(20);
            ws.Cells["C2"].PutValue(30);
            ws.Cells["D2"].PutValue(40);

            // Add a rectangle shape that is placed well within the visible area
            ws.Shapes.AddRectangle(1, 0, 1, 0, 80, 120);

            // Add a rectangle shape that starts outside the visible area (row 10, column 10)
            ws.Shapes.AddRectangle(10, 0, 10, 0, 80, 120);

            // Add a rectangle shape that starts before the first row/column (negative indices are not allowed,
            // but we simulate by setting the pixel offsets to a large negative value)
            Shape s = ws.Shapes.AddRectangle(0, 0, 0, 0, 80, 120);
            s.Top = -50;   // moves the shape upward beyond the top edge
            s.Left = -70;  // moves the shape leftward beyond the left edge

            wb.Save(path);
        }
    }
}