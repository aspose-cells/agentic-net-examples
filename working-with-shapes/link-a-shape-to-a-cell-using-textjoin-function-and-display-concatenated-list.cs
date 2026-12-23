// Title: How to link an Aspose.Cells TextBox shape to a cell using the TEXTJOIN formula in C#
// Common Searches: Aspose.Cells C# link textbox shape to cell formula TEXTJOIN | display concatenated list from A2:A5 in a shape using TEXTJOIN | set shape text to =B1 formula programmatically with Aspose.Cells | create dynamic textbox that updates with TEXTJOIN result in Excel using C# | calculate TEXTJOIN and bind result to a shape in Aspose.Cells workbook
// Tags: Aspose.Cells linked textbox shape | TEXTJOIN result binding to shape | C# shape text synchronization with cell | Excel shape content driven by formula | add textbox shape referencing cell formula

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeLinkTextJoinDemo
{
    // The example creates a workbook, fills cells A2:A5 with sample strings, inserts a TEXTJOIN formula in B1 to concatenate those values, adds a TextBox shape at a specific location, links the shape's text to cell B1 by assigning the Text property "=B1", calculates all formulas, and saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to output file
                const string outputPath = "ShapeLinkedTextJoin.xlsx";

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 1. Populate sample data that will be concatenated
                // ------------------------------------------------------------
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["A4"].PutValue("Cherry");
                sheet.Cells["A5"].PutValue("Date");

                // ------------------------------------------------------------
                // 2. Add a TEXTJOIN formula in a helper cell (B1)
                // ------------------------------------------------------------
                // The formula concatenates the values in A2:A5 separated by ", "
                // TRUE means ignore empty cells
                sheet.Cells["B1"].Formula = @"=TEXTJOIN("","", TRUE, A2:A5)";

                // ------------------------------------------------------------
                // 3. Add a TextBox shape that will display the result of the formula
                // ------------------------------------------------------------
                // Parameters: upper left row, top offset (pixels), upper left column,
                // left offset (pixels), height (pixels), width (pixels)
                int upperLeftRow = 7;      // Row index (0‑based)
                int top = 0;
                int upperLeftColumn = 1;   // Column B (0‑based)
                int left = 0;
                int height = 100;
                int width = 300;

                Shape textbox = sheet.Shapes.AddTextBox(upperLeftRow, top, upperLeftColumn, left, height, width);

                // Link the textbox text to the helper cell B1
                // Setting the Text property to a formula (e.g., "=B1") creates a link.
                textbox.Text = "=B1";

                // Optional: format the textbox appearance
                textbox.Font.Size = 12;
                textbox.Font.IsBold = true;
                // Note: Fill.ForeColor, Line.WeightPt, and Line.Color are not available in all versions,
                // so they are omitted for compatibility.

                // ------------------------------------------------------------
                // 4. Calculate all formulas so that the TEXTJOIN result is evaluated
                // ------------------------------------------------------------
                workbook.CalculateFormula();

                // ------------------------------------------------------------
                // 5. Verify the result (write to console)
                // ------------------------------------------------------------
                string concatenatedResult = sheet.Cells["B1"].StringValue;
                Console.WriteLine("TEXTJOIN result in B1: " + concatenatedResult);
                Console.WriteLine("Shape linked text (should match B1): " + textbox.Text);

                // ------------------------------------------------------------
                // 6. Save the workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
