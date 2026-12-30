using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsShapeAnchorDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate some sample data (optional, just to have visible cells)
                sheet.Cells["A1"].PutValue("Header");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["C3"].PutValue(20);
                sheet.Cells["D4"].PutValue(30);

                // ------------------------------------------------------------
                // 1. Add a rectangle shape and anchor it to a specific cell range
                // ------------------------------------------------------------
                // Define the cell range that will act as the anchor (B2:D5)
                int startRow = 1;      // B2 -> row index 1 (zero‑based)
                int startColumn = 1;   // B2 -> column index 1
                int endRow = 4;        // D5 -> row index 4
                int endColumn = 3;     // D5 -> column index 3

                // Add a rectangle shape. The pixel offsets are set to 0 for simplicity.
                Shape rect = sheet.Shapes.AddRectangle(startRow, startColumn, 0, 0, endRow, endColumn);

                // Set the shape's placement so it moves and resizes with the anchored cells
                rect.Placement = PlacementType.MoveAndSize;

                // Optional visual formatting (basic line weight)
                rect.Line.Weight = 1.5;

                Console.WriteLine("=== Shape created and anchored to range B2:D5 ===");
                PrintShapePosition(rect);

                // ------------------------------------------------------------
                // 2. Save the workbook before any modifications (for reference)
                // ------------------------------------------------------------
                string beforePath = "ShapeAnchor_BeforeInsert.xlsx";
                SaveWorkbook(workbook, beforePath);
                Console.WriteLine($"Workbook saved before insertion: {beforePath}");

                // ------------------------------------------------------------
                // 3. Insert rows and columns that affect the anchored range
                // ------------------------------------------------------------
                // Insert 2 rows above row 2 (zero‑based index 1)
                sheet.Cells.InsertRows(startRow, 2);
                // Insert 1 column to the left of column B (zero‑based index 1)
                sheet.Cells.InsertColumns(startColumn, 1);

                // After insertion, the original range B2:D5 has shifted.
                // Because the shape's Placement is MoveAndSize, it should now be anchored to the new range.
                Console.WriteLine("\n=== After inserting rows and columns ===");
                PrintShapePosition(rect);

                // ------------------------------------------------------------
                // 4. Save the workbook after insertion to verify the behavior
                // ------------------------------------------------------------
                string afterPath = "ShapeAnchor_AfterInsert.xlsx";
                SaveWorkbook(workbook, afterPath);
                Console.WriteLine($"Workbook saved after insertion: {afterPath}");

                Console.WriteLine("\nDemo completed. Open the generated Excel files to see the shape movement.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }

        /// <summary>
        /// Saves the workbook to the specified path, ensuring the directory exists.
        /// </summary>
        private static void SaveWorkbook(Workbook workbook, string path)
        {
            try
            {
                string directory = Path.GetDirectoryName(path);
                if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                workbook.Save(path);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook '{path}': {ex.Message}");
                throw;
            }
        }

        /// <summary>
        /// Helper method to output the current position of a shape.
        /// </summary>
        /// <param name="shape">The shape whose coordinates are printed.</param>
        private static void PrintShapePosition(Shape shape)
        {
            Console.WriteLine($"UpperLeftRow    : {shape.UpperLeftRow}");
            Console.WriteLine($"UpperLeftColumn : {shape.UpperLeftColumn}");
            Console.WriteLine($"LowerRightRow   : {shape.LowerRightRow}");
            Console.WriteLine($"LowerRightColumn: {shape.LowerRightColumn}");
            Console.WriteLine($"Placement       : {shape.Placement}");
        }
    }
}