// Title: Add a rectangle shape with multi‑line text linked to a cell containing line breaks using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# link shape text to cell value with line breaks | display multi line cell content inside a rectangle shape in Excel using Aspose.Cells | preserve newline characters when assigning worksheet cell text to a shape in Aspose.Cells .NET | enable text wrapping and center alignment for a linked shape in an Aspose.Cells workbook
// Tags: add rectangle shape with linked text Aspose.Cells | preserve newline characters in shape text Aspose.Cells | enable text wrapping for Excel shape Aspose.Cells | center shape text horizontally and vertically Aspose.Cells | assign cell string value to shape Text property Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeLinkedToCellDemo
{
    // The example creates a new workbook, writes a multi‑line string with Environment.NewLine into cell A1, adds a rectangle shape, assigns the cell's string value to the shape's Text property, enables text wrapping, centers the text both horizontally and vertically, and saves the file as ShapeLinkedToCell.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "DemoSheet";

                // Put multi‑line text into a cell (using Environment.NewLine for line breaks)
                string multiLineText = "First line" + Environment.NewLine +
                                       "Second line" + Environment.NewLine +
                                       "Third line";
                Cell sourceCell = worksheet.Cells["A1"];
                sourceCell.PutValue(multiLineText);

                // Add a rectangle shape that will display the same text
                // Parameters: upperRow, leftColumn, upperOffsetPixels, leftOffsetPixels, width, height
                Shape shape = worksheet.Shapes.AddRectangle(2, 0, 0, 0, 300, 100);

                // Link the shape's text to the cell's value (preserves line breaks)
                shape.Text = sourceCell.StringValue;

                // Enable text wrapping inside the shape
                shape.IsTextWrapped = true;

                // Optional: center the text horizontally and vertically
                shape.TextHorizontalAlignment = TextAlignmentType.Center;
                shape.TextVerticalAlignment = TextAlignmentType.Center;

                // Save the workbook
                string outputPath = "ShapeLinkedToCell.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved to '{outputPath}'.");
                Console.WriteLine("Cell A1 value:");
                Console.WriteLine(sourceCell.StringValue);
                Console.WriteLine("Shape text (should match the cell value with line breaks):");
                Console.WriteLine(shape.Text);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
