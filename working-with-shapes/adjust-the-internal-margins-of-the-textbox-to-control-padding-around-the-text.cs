using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Drawing.Texts;

namespace TextBoxMarginDemo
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

                // Add a textbox to the worksheet.
                // Parameters: upper left row, upper left column, height (pixels), width (pixels)
                int textboxIndex = worksheet.TextBoxes.Add(2, 2, 100, 300);
                TextBox textBox = worksheet.TextBoxes[textboxIndex];

                // Set the displayed text
                textBox.Text = "This textbox demonstrates custom internal margins (padding).";

                // ------------------------------------------------------------
                // Approach 1 – Using TextBoxOptions (direct margin properties)
                // ------------------------------------------------------------
                textBox.TextBoxOptions.LeftMarginPt = 12.0;   // 12 points left padding
                textBox.TextBoxOptions.RightMarginPt = 12.0;  // 12 points right padding
                textBox.TextBoxOptions.TopMarginPt = 6.0;    // 6 points top padding
                textBox.TextBoxOptions.BottomMarginPt = 6.0; // 6 points bottom padding

                // ------------------------------------------------------------
                // Approach 2 – Using ShapeTextAlignment (more detailed control)
                // ------------------------------------------------------------
                // Access the TextBody's alignment settings
                ShapeTextAlignment alignment = textBox.TextBody.TextAlignment;

                // Turn off automatic margins to use the values set above
                alignment.IsAutoMargin = false;

                // Apply the same margins (optional – demonstrates both APIs)
                alignment.LeftMarginPt = textBox.TextBoxOptions.LeftMarginPt;
                alignment.RightMarginPt = textBox.TextBoxOptions.RightMarginPt;
                alignment.TopMarginPt = textBox.TextBoxOptions.TopMarginPt;
                alignment.BottomMarginPt = textBox.TextBoxOptions.BottomMarginPt;

                // Enable text wrapping so the padding effect is visible with long text
                alignment.IsTextWrapped = true;

                // Save the workbook
                string outputPath = "TextBoxMarginsDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Internal margins (points) applied to the textbox:");
                Console.WriteLine($"Left:   {alignment.LeftMarginPt}");
                Console.WriteLine($"Right:  {alignment.RightMarginPt}");
                Console.WriteLine($"Top:    {alignment.TopMarginPt}");
                Console.WriteLine($"Bottom: {alignment.BottomMarginPt}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while creating the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}