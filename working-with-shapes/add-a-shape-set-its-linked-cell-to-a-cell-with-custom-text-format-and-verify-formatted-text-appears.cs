// Title: Create a TextBox shape linked to a formatted cell and validate its displayed text with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# add TextBox shape and link it to a cell with custom font formatting | how to verify that a linked shape shows the same styled text as its source cell using Aspose.Cells | C# example for setting a linked cell on a shape and preserving cell font style in Aspose.Cells | Aspose.Cells .NET retrieve text from a TextBox shape linked to a formatted worksheet cell | link a shape to a cell and check displayed value in an Excel file with Aspose.Cells C#
// Tags: textbox shape linked cell Aspose.Cells | custom font formatting cell Aspose.Cells | shape text verification C# Aspose.Cells | linked shape display formatted cell value | save workbook with linked shape Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeLinkedCellDemo
{
    // The example creates a new workbook, applies a custom Calibri font (size 14, dark blue, bold, italic) to cell A1, adds a TextBox shape, links the shape to the formatted cell, reads the shape's displayed text to confirm it matches the cell value, and saves the workbook as an XLSX file using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "ShapeLinkedCellDemo.xlsx";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 1. Create a cell with custom text formatting
                // ------------------------------------------------------------
                const string linkedCellName = "A1";
                Cell linkedCell = sheet.Cells[linkedCellName];
                linkedCell.PutValue("Formatted Text");

                // Define a style with custom font attributes
                Style style = workbook.CreateStyle();
                style.Font.Name = "Calibri";
                style.Font.Size = 14;
                style.Font.Color = Color.DarkBlue;
                style.Font.IsBold = true;
                style.Font.IsItalic = true;

                // Apply only the font-related formatting to the cell
                StyleFlag flag = new StyleFlag { Font = true };
                linkedCell.SetStyle(style, flag);

                // ------------------------------------------------------------
                // 2. Add a TextBox shape and link it to the formatted cell
                // ------------------------------------------------------------
                int upperLeftRow = 2;      // zero‑based row index
                int topOffset = 0;
                int upperLeftColumn = 2;   // zero‑based column index
                int leftOffset = 0;
                int height = 60;
                int width = 200;

                // Add a TextBox shape to the worksheet
                Shape textBox = sheet.Shapes.AddTextBox(upperLeftRow, topOffset, upperLeftColumn, leftOffset, height, width);

                // Link the shape to the cell; the shape will display the cell's value
                textBox.LinkedCell = linkedCellName;

                // Optional: give the shape a visible border (commented out if API version lacks these members)
                // textBox.Line.Color = Color.Gray;
                // textBox.Line.Weight = 1.0f; // weight in points

                // ------------------------------------------------------------
                // 3. Verify that the shape reflects the cell's text
                // ------------------------------------------------------------
                string shapeText = textBox.Text;
                string cellText = linkedCell.StringValue;

                Console.WriteLine($"Cell [{linkedCellName}] value   : {cellText}");
                Console.WriteLine($"Shape linked cell address    : {textBox.LinkedCell}");
                Console.WriteLine($"Shape displayed text (raw)  : {shapeText}");

                if (shapeText == cellText)
                    Console.WriteLine("Verification succeeded: Shape text matches cell value.");
                else
                    Console.WriteLine("Verification failed: Shape text does not match cell value.");

                // ------------------------------------------------------------
                // 4. Save the workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
