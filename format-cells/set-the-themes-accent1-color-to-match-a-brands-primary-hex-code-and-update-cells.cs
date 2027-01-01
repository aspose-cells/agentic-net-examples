// Title: Apply a brand hex color to font and solid background for a specific cell range using Aspose.Cells for .NET (C#)
// Common Searches: how to use a hex color string to set font color in Aspose.Cells C# | apply a custom style to a B2:D4 range in an Excel workbook with Aspose.Cells .NET | convert HTML hex code to System.Drawing.Color for Excel styling in C# | create a solid background with white foreground using Aspose.Cells style flag
// Tags: Aspose.Cells set font color from hex code C# | apply custom style to Excel range Aspose.Cells .NET | HTML hex to System.Drawing.Color conversion C# | solid background with white foreground Aspose.Cells style | populate cell range with values Aspose.Cells C#

using System;
using System.Drawing;
using Aspose.Cells;

// The example creates a new workbook, converts a brand hex string to a System.Drawing.Color, builds a style that uses the brand color for the font and a solid white foreground, fills cells B2:D4 with sample text, applies the style to the entire range, and saves the workbook as BrandThemeDemo.xlsx.
class Program
{
    static void Main()
    {
        const string outputPath = "BrandThemeDemo.xlsx";
        const string brandHex = "#FF5733";

        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Convert hex to System.Drawing.Color
            Color brandColor = ColorTranslator.FromHtml(brandHex);

            // --------------------------------------------------------------------
            // 1. Create a style that uses the brand color for the font
            // --------------------------------------------------------------------
            Style brandStyle = workbook.CreateStyle();
            brandStyle.Font.Color = brandColor;          // Set font color to brand color
            brandStyle.Font.Size = 12;                  // Make the font a bit larger
            brandStyle.Font.IsBold = true;              // Bold for visibility
            brandStyle.Pattern = BackgroundType.Solid;  // Solid background
            brandStyle.ForegroundColor = Color.White;   // Contrast background

            // --------------------------------------------------------------------
            // 2. Apply the style to a range and populate some data
            // --------------------------------------------------------------------
            Aspose.Cells.Range targetRange = worksheet.Cells.CreateRange("B2", "D4");

            // Fill the range with sample values
            int rows = targetRange.RowCount;
            int cols = targetRange.ColumnCount;
            for (int r = 0; r < rows; r++)
            {
                for (int c = 0; c < cols; c++)
                {
                    targetRange[r, c].PutValue($"Brand {r + 1},{c + 1}");
                }
            }

            // Apply the style to the entire range
            StyleFlag flag = new StyleFlag { All = true };
            targetRange.ApplyStyle(brandStyle, flag);

            // --------------------------------------------------------------------
            // 3. Save the workbook
            // --------------------------------------------------------------------
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
