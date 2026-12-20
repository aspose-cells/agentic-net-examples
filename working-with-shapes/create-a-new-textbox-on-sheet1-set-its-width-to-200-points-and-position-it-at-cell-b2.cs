// Title: Add a 200‑point wide TextBox to Sheet1 at cell B2 using Aspose.Cells for .NET (C#)
// Common Searches: how to insert a textbox shape at B2 in an Excel file with Aspose.Cells C# | setting textbox width in points with Aspose.Cells .NET API | Aspose.Cells C# add textbox to a specific worksheet cell | create textbox on Sheet1 and define its dimensions using Aspose.Cells | position a textbox at row 2 column 2 with Aspose.Cells
// Tags: add textbox Aspose.Cells C# | textbox width points Aspose.Cells | position textbox at cell B2 Aspose.Cells | Aspose.Cells shape dimensions | worksheet textbox creation Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The example creates a new workbook, accesses Sheet1, adds a TextBox shape anchored at cell B2 (row 1, column 1) with a width of 200 points (height 100 points), sets sample text, and saves the file as TextBoxAtB2.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook.
            Workbook workbook = new Workbook();

            // Get the first worksheet (named Sheet1 by default) and ensure the name.
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Sheet1";

            // Add a TextBox positioned at cell B2.
            // Row and column indices are zero‑based, so B2 => row 1, column 1.
            // The Add method signature is Add(int upperLeftRow, int upperLeftColumn, int height, int width).
            int height = 100; // arbitrary height in points
            int width = 200;  // required width in points
            int textboxIndex = sheet.TextBoxes.Add(1, 1, height, width);

            // Retrieve the newly added TextBox.
            TextBox textbox = sheet.TextBoxes[textboxIndex];

            // Explicitly set the width to 200 points (in case the Add method uses a different unit).
            textbox.Width = width;

            // Optional: set some sample text to verify the box appears correctly.
            textbox.Text = "Sample TextBox";

            // Save the workbook to a file.
            string outputPath = "TextBoxAtB2.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
