using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeOverMergedRangeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Define the merged range (B2:D4) -> zero‑based indices: rows 1‑3, columns 1‑3
                int firstRow = 1;      // B2 row index
                int firstColumn = 1;   // B2 column index
                int lastRow = 3;       // D4 row index
                int lastColumn = 3;    // D4 column index

                // Merge the cells
                // Use an alias to avoid ambiguity with System.Range
                Aspose.Cells.Range mergedRange = worksheet.Cells.CreateRange(
                    firstRow,
                    firstColumn,
                    lastRow - firstRow + 1,
                    lastColumn - firstColumn + 1);
                mergedRange.Merge();

                // Add a rectangle shape that will cover the merged area
                // AddShape(type, upperLeftRow, upperLeftColumn, topOffsetPixels, leftOffsetPixels, widthPixels, heightPixels)
                Shape shape = worksheet.Shapes.AddShape(
                    MsoDrawingType.Rectangle,
                    firstRow,          // Upper left row
                    firstColumn,       // Upper left column
                    0,                 // Top offset in pixels
                    0,                 // Left offset in pixels
                    0,                 // Width in pixels (0 means auto‑size to cell)
                    0);                // Height in pixels (0 means auto‑size to cell)

                // Ensure the shape moves and resizes with the cells
                shape.Placement = PlacementType.MoveAndSize;

                // Explicitly set the shape's bounds to match the merged range
                shape.UpperLeftRow = firstRow;
                shape.UpperLeftColumn = firstColumn;
                shape.LowerRightRow = lastRow;
                shape.LowerRightColumn = lastColumn;

                // Calculate the last row/column of the merged range (Range does not expose LastRow/LastColumn)
                int mergedLastRow = mergedRange.FirstRow + mergedRange.RowCount - 1;
                int mergedLastColumn = mergedRange.FirstColumn + mergedRange.ColumnCount - 1;

                // Verification: compare shape bounds with merged range bounds
                bool isAligned =
                    shape.UpperLeftRow == mergedRange.FirstRow &&
                    shape.UpperLeftColumn == mergedRange.FirstColumn &&
                    shape.LowerRightRow == mergedLastRow &&
                    shape.LowerRightColumn == mergedLastColumn;

                if (isAligned)
                {
                    Console.WriteLine("Success: Shape is correctly positioned over the merged cell range.");
                }
                else
                {
                    Console.WriteLine("Failure: Shape position does not match the merged range.");
                    Console.WriteLine($"Shape UpperLeftRow: {shape.UpperLeftRow}, Expected: {mergedRange.FirstRow}");
                    Console.WriteLine($"Shape UpperLeftColumn: {shape.UpperLeftColumn}, Expected: {mergedRange.FirstColumn}");
                    Console.WriteLine($"Shape LowerRightRow: {shape.LowerRightRow}, Expected: {mergedLastRow}");
                    Console.WriteLine($"Shape LowerRightColumn: {shape.LowerRightColumn}, Expected: {mergedLastColumn}");
                }

                // Save the workbook to verify visually if needed
                string outputPath = "ShapeOverMergedRange.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}