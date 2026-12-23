// Title: Duplicate a TextBox shape, attach the copy to another cell, and compare their texts using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# duplicate a TextBox shape and link it to a different cell | How to use Shapes.AddCopy to copy a shape to another cell in an Excel worksheet with Aspose.Cells | Compare original and copied TextBox shape text in a workbook using Aspose.Cells .NET | Set duplicated shape placement to MoveAndSize with Aspose.Cells C# example | Programmatically copy a shape, change its font color, and save the workbook in Aspose.Cells
// Tags: Shapes.AddCopy method Aspose.Cells | duplicate TextBox shape Aspose.Cells | link shape to cell placement MoveAndSize | compare TextBox contents C# | shape anchoring cell Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeDuplicateDemo
{
    // The example creates a workbook, adds a TextBox anchored to cell B2, duplicates it to cell D5 using Shapes.AddCopy, sets the duplicate's placement to MoveAndSize, modifies its text and font color, compares the texts of the original and duplicate shapes, and saves the result as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Add an original TextBox shape anchored to cell B2 (row 1, column 1).
                int originalTextBoxIndex = worksheet.TextBoxes.Add(1, 1, 200, 60);
                TextBox originalTextBox = worksheet.TextBoxes[originalTextBoxIndex];
                originalTextBox.Text = "Original Shape Text";
                originalTextBox.Font.Size = 12;
                originalTextBox.Font.Color = Color.Blue;
                originalTextBox.Placement = PlacementType.FreeFloating; // independent of cells

                // 3. Duplicate the original shape using ShapeCollection.AddCopy.
                //    Provide the source shape and the target cell position (row 4, column 3).
                Shape duplicateShape = worksheet.Shapes.AddCopy(
                    sourceShape: originalTextBox,
                    topRow: 4,          // zero‑based row index for the upper‑left corner
                    top: 0,             // pixel offset inside the row
                    leftColumn: 3,      // zero‑based column index for the upper‑left corner
                    left: 0);           // pixel offset inside the column

                // Cast the duplicated shape back to TextBox to access text‑related properties.
                TextBox duplicateTextBox = duplicateShape as TextBox;
                if (duplicateTextBox == null)
                {
                    Console.WriteLine("The duplicated shape is not a TextBox. Unable to continue.");
                    return;
                }

                // 4. Link the duplicate to the new cell and make it move and size with the cell.
                duplicateTextBox.Placement = PlacementType.MoveAndSize;

                // Optionally change the displayed text to demonstrate independence.
                duplicateTextBox.Text = "Duplicate Shape Text";
                duplicateTextBox.Font.Color = Color.DarkGreen;

                // 5. Compare the displayed contents of the two shapes.
                bool textsAreEqual = string.Equals(
                    originalTextBox.Text,
                    duplicateTextBox.Text,
                    StringComparison.Ordinal);

                Console.WriteLine("Original TextBox Text : " + originalTextBox.Text);
                Console.WriteLine("Duplicate TextBox Text: " + duplicateTextBox.Text);
                Console.WriteLine("Are the displayed texts equal? " + (textsAreEqual ? "Yes" : "No"));

                // 6. Save the workbook to verify the result visually.
                string outputPath = "ShapeDuplicateDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
