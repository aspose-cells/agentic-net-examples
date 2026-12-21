// Title: Create a TextBox shape linked to a formatted cell and validate font styling using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# link a TextBox shape to a cell and keep the cell's bold blue font | how to check that a linked shape displays the same text as its source cell in Aspose.Cells | compare font size and color of a linked TextBox shape with the original cell using Aspose.Cells .NET | example code to verify linked shape font attributes after linking to a styled cell in C# | save workbook after adding a linked TextBox shape to a formatted cell with Aspose.Cells
// Tags: add textbox shape linked cell Aspose.Cells | styled cell font inheritance linked shape .NET | compare shape text with cell value C# | verify shape font bold color size Aspose.Cells | save workbook with linked shape example

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace LinkedShapeDemo
{
    // The example creates a new workbook, applies bold blue 16‑point formatting to cell A1, adds a TextBox shape, links the shape to the cell, and programmatically verifies that the shape's displayed text and font properties (bold, color, size) match those of the source cell. Results are printed to the console and the workbook is saved as LinkedShapeDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Put formatted text into a cell (A1)
                Cell targetCell = worksheet.Cells["A1"];
                targetCell.PutValue("Formatted Text");

                // Create a style with bold, blue color and larger font size
                Style cellStyle = workbook.CreateStyle();
                cellStyle.Font.IsBold = true;
                cellStyle.Font.Color = Color.Blue;
                cellStyle.Font.Size = 16;
                targetCell.SetStyle(cellStyle);

                // 3. Add a TextBox shape to the worksheet
                // Parameters: upperLeftRow, top (pixel offset), upperLeftColumn, left (pixel offset), height (pixels), width (pixels)
                int upperLeftRow = 2;   // Row index where the shape starts
                int top = 0;            // Pixel offset from the top of the row
                int upperLeftColumn = 2; // Column index where the shape starts
                int left = 0;           // Pixel offset from the left of the column
                int height = 50;        // Height of the shape in pixels
                int width = 200;        // Width of the shape in pixels

                Shape textBox = worksheet.Shapes.AddTextBox(upperLeftRow, top, upperLeftColumn, left, height, width);

                // 4. Link the shape to the formatted cell
                textBox.LinkedCell = "A1";

                // 5. Verify that the shape displays the same text as the cell
                string shapeText = textBox.Text;               // Text displayed by the shape
                string cellText = targetCell.StringValue;      // Text stored in the cell
                bool textMatches = string.Equals(shapeText, cellText, StringComparison.Ordinal);

                // 6. Verify that the shape inherits the cell's font formatting
                // Note: Linked shapes copy the cell's display text but do NOT automatically copy font formatting.
                // For demonstration, we will manually compare the font properties.
                bool isBoldMatch = textBox.Font.IsBold == cellStyle.Font.IsBold;
                bool isColorMatch = textBox.Font.Color.ToArgb() == cellStyle.Font.Color.ToArgb();
                bool isSizeMatch = Math.Abs(textBox.Font.Size - cellStyle.Font.Size) < 0.01;

                // Output verification results
                Console.WriteLine("=== Verification Results ===");
                Console.WriteLine($"Cell Text          : \"{cellText}\"");
                Console.WriteLine($"Shape Text         : \"{shapeText}\"");
                Console.WriteLine($"Text matches       : {textMatches}");
                Console.WriteLine($"Bold matches       : {isBoldMatch}");
                Console.WriteLine($"Color matches      : {isColorMatch}");
                Console.WriteLine($"Font size matches  : {isSizeMatch}");

                // 7. Save the workbook to inspect the result manually if needed
                string outputPath = "LinkedShapeDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
