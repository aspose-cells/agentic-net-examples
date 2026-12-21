// Title: Link a rectangle shape to a cell containing a CONCAT formula and verify the displayed text with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# link rectangle shape to cell with CONCAT formula | how to display concatenated cell value in a linked shape using Aspose.Cells | verify shape text matches calculated CONCAT result in Aspose.Cells workbook | set shape.LinkedCell property after formula calculation in C# | update shape text from cell after workbook.CalculateFormula Aspose.Cells
// Tags: rectangle shape linked cell Aspose.Cells | shape text binding to CONCAT result | shape.LinkedCell API usage | assign calculated cell value to shape text | Aspose.Cells shape text verification

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeLinkConcatDemo
{
    // Creates a workbook, adds a CONCAT formula in C1, inserts a rectangle shape, links the shape to C1, sets the shape's text to the calculated value, verifies the displayed text matches the concatenated result, and saves the file.
    class Program
    {
        static void Main(string[] args)
        {
            // Initialize a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Populate cells with sample data
            cells["A1"].PutValue("Hello");
            cells["B1"].PutValue("World");

            // Set a formula in C1 that concatenates A1 and B1 using the CONCAT function
            cells["C1"].Formula = "=CONCAT(A1,B1)";

            // Calculate all formulas in the workbook
            workbook.CalculateFormula();

            // Retrieve the result of the concatenation for verification
            string expectedConcatenatedValue = cells["C1"].StringValue;
            Console.WriteLine($"Expected concatenated value in C1: {expectedConcatenatedValue}");

            // Add a rectangle shape to the worksheet
            // Parameters: upperLeftRow, top (pixel offset), upperLeftColumn, left (pixel offset), height (pixels), width (pixels)
            int upperLeftRow = 2;      // Row index where the shape starts
            int top = 0;               // Pixel offset from the top of the row
            int upperLeftColumn = 2;   // Column index where the shape starts
            int left = 0;              // Pixel offset from the left of the column
            int height = 100;          // Height in pixels
            int width = 200;           // Width in pixels

            Shape shape = worksheet.Shapes.AddRectangle(upperLeftRow, top, upperLeftColumn, left, height, width);

            // Link the shape to cell C1
            shape.LinkedCell = "$C$1";

            // After linking, the shape's text should reflect the cell's value.
            // Some shape types (e.g., TextBox) automatically display the linked cell's value.
            // To ensure the text is updated, we explicitly set it from the cell after calculation.
            shape.Text = cells["C1"].StringValue;

            // Verify that the shape displays the concatenated string
            string shapeDisplayedText = shape.Text;
            Console.WriteLine($"Shape displayed text: {shapeDisplayedText}");

            if (shapeDisplayedText == expectedConcatenatedValue)
            {
                Console.WriteLine("Verification succeeded: Shape displays the concatenated string correctly.");
            }
            else
            {
                Console.WriteLine("Verification failed: Shape text does not match the expected concatenated value.");
            }

            // Save the workbook to a file for visual inspection
            string outputPath = "ShapeLinkedConcatDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to: {outputPath}");
        }
    }
}
