// Title: Add a rectangle shape and position it using column‑index pixel offset (UpperDeltaX) in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set shape UpperDeltaX based on column width | calculate column width in pixels and use it to offset a shape in a worksheet | verify that a shape's position persists after saving an Excel file with Aspose.Cells | place a rectangle shape at a specific column using pixel coordinates in Aspose.Cells .NET
// Tags: add rectangle shape Aspose.Cells | shape pixel offset UpperDeltaX | column width to pixel conversion Aspose.Cells | shape absolute positioning by column index | shape position persistence after workbook save

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapePositionDemo
{
    // The example creates a workbook, computes the pixel width of a target column, adds a rectangle shape, anchors it to a row and column, and applies a horizontal pixel offset (UpperDeltaX) derived from the column index. It then saves the file, reloads it, and confirms that the shape's row, column, and pixel offset are retained.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 1. Define the target column index (0‑based) and calculate its width in pixels
                // ------------------------------------------------------------
                int targetColumnIndex = 1; // Column B (0 = A, 1 = B, ...)
                double columnWidthInPixels = worksheet.Cells.GetColumnWidthPixel(targetColumnIndex);
                int absoluteOffsetPixels = (int)Math.Round(targetColumnIndex * columnWidthInPixels);

                Console.WriteLine($"Target column index: {targetColumnIndex}");
                Console.WriteLine($"Column width (pixels): {columnWidthInPixels:F2}");
                Console.WriteLine($"Calculated absolute offset (pixels): {absoluteOffsetPixels}");

                // ------------------------------------------------------------
                // 2. Add a rectangle shape
                // ------------------------------------------------------------
                RectangleShape shape = worksheet.Shapes.AddRectangle(1, 0, 0, 0, 120, 60);
                // Store the shape's index for later verification
                int shapeIndex = worksheet.Shapes.Count - 1;

                // ------------------------------------------------------------
                // 3. Set the shape's absolute position using UpperDeltaX (horizontal offset)
                // ------------------------------------------------------------
                shape.UpperLeftRow = 1;          // Anchor to row 2 (0‑based)
                shape.UpperLeftColumn = 0;       // Anchor to column A
                shape.UpperDeltaX = absoluteOffsetPixels; // Horizontal offset in pixels
                shape.UpperDeltaY = 0;           // No vertical offset

                Console.WriteLine($"Shape added. Index: {shapeIndex}");
                Console.WriteLine($"Shape anchor row: {shape.UpperLeftRow}, column: {shape.UpperLeftColumn}");
                Console.WriteLine($"Shape horizontal offset (UpperDeltaX): {shape.UpperDeltaX} pixels");

                // ------------------------------------------------------------
                // 4. Save the workbook
                // ------------------------------------------------------------
                string outputPath = "ShapePositionDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");

                // ------------------------------------------------------------
                // 5. Reload the workbook to verify that the shape's position persisted
                // ------------------------------------------------------------
                if (File.Exists(outputPath))
                {
                    Workbook loadedWorkbook = new Workbook(outputPath);
                    Worksheet loadedSheet = loadedWorkbook.Worksheets[0];
                    Shape loadedShape = loadedSheet.Shapes[shapeIndex];

                    Console.WriteLine("\n--- Verification after reload ---");
                    Console.WriteLine($"Loaded shape anchor row: {loadedShape.UpperLeftRow}");
                    Console.WriteLine($"Loaded shape anchor column: {loadedShape.UpperLeftColumn}");
                    Console.WriteLine($"Loaded shape horizontal offset (UpperDeltaX): {loadedShape.UpperDeltaX} pixels");
                }
                else
                {
                    Console.WriteLine($"Error: Saved file '{outputPath}' was not found.");
                }

                // Keep console window open when run outside of IDE
                Console.WriteLine("\nPress any key to exit...");
                Console.ReadKey();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
