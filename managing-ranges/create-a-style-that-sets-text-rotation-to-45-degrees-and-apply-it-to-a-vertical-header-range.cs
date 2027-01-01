// Title: How to create a 45-degree rotated text style and apply it to a vertical header range using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set cell text rotation to 45 degrees | apply a style with rotation to a range in Aspose.Cells .NET | vertical header formatting with rotated text using Aspose.Cells | C# Aspose.Cells style flag apply to A1:A10 range | adjust column width for rotated header cells Aspose.Cells
// Tags: text rotation style Aspose.Cells .NET | apply style to range Aspose.Cells | vertical header formatting Excel Aspose.Cells | styleflag all attributes Aspose.Cells | set column width for rotated text Aspose.Cells

using System;
using Aspose.Cells;
using System.Drawing;

namespace AsposeCellsStyleDemo
{
    // The example creates a workbook, defines a style with a 45-degree text rotation and custom font/background, applies the style to the vertical header range A1:A10, adjusts the column width for proper display, and saves the file as VerticalHeaderStyle.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "Data";

                // Populate some sample data (optional, just to see the effect)
                for (int row = 0; row < 10; row++)
                {
                    worksheet.Cells[row, 0].PutValue($"Header {row + 1}");
                    worksheet.Cells[row, 1].PutValue($"Value {row + 1}");
                }

                // Define the vertical header range (e.g., A1:A10)
                Aspose.Cells.Range headerRange = worksheet.Cells.CreateRange("A1:A10");

                // Create a new style
                Style rotatedStyle = workbook.CreateStyle();

                // Set text rotation to 45 degrees (counter‑clockwise)
                rotatedStyle.RotationAngle = 45;

                // Optional visual settings for clarity
                rotatedStyle.Font.Name = "Arial";
                rotatedStyle.Font.Size = 12;
                rotatedStyle.Font.IsBold = true;
                rotatedStyle.Font.Color = Color.White;
                rotatedStyle.ForegroundColor = Color.DarkBlue;
                rotatedStyle.Pattern = BackgroundType.Solid;

                // Apply all style attributes
                StyleFlag flag = new StyleFlag { All = true };

                // Apply the style to the header range
                headerRange.ApplyStyle(rotatedStyle, flag);

                // Adjust column width so the rotated text is fully visible
                worksheet.Cells.SetColumnWidth(0, 20);

                // Save the workbook
                string outputPath = "VerticalHeaderStyle.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
