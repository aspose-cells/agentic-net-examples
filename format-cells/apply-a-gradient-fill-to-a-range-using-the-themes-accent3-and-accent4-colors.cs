// Title: Create a vertical two‑color gradient fill using workbook theme Accent3 and Accent4 for a cell range in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# apply vertical gradient fill with theme Accent3 and Accent4 colors | how to set two‑color gradient style on a range of cells using Aspose.Cells .NET | retrieve default theme colors in Aspose.Cells and use them for cell formatting | apply gradient style to range B2:E6 with Aspose.Cells for .NET | set vertical two‑color gradient on Excel cells using Aspose.Cells API
// Tags: vertical gradient fill using theme accents Aspose.Cells | two‑color gradient style application Aspose.Cells .NET | cell range style application Aspose.Cells | workbook theme color extraction Aspose.Cells | gradient style flag configuration Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace GradientFillExample
{
    // The example creates a new workbook, defines the range B2:E6, retrieves the default theme's Accent3 and Accent4 colors, builds a style with a vertical two‑color gradient using those colors, marks the style as a gradient, applies it to the range with a full StyleFlag, adds a label cell, and saves the workbook as GradientFill_Accent3_Accent4.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path where the resulting workbook will be saved
                const string outputPath = "GradientFill_Accent3_Accent4.xlsx";

                // Create a new workbook (empty)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // Define the range that will receive the gradient fill (B2:E6)
                Aspose.Cells.Range targetRange = sheet.Cells.CreateRange("B2:E6");

                // Retrieve the theme colors Accent3 and Accent4 from the workbook's default theme
                Color accent3 = workbook.GetThemeColor(ThemeColorType.Accent3);
                Color accent4 = workbook.GetThemeColor(ThemeColorType.Accent4);

                // Create a new style object
                Style gradientStyle = workbook.CreateStyle();

                // Apply a two‑color vertical gradient using the retrieved theme colors
                gradientStyle.SetTwoColorGradient(accent3, accent4, GradientStyleType.Vertical, 1);
                gradientStyle.IsGradient = true; // Required for older Excel versions

                // Prepare a StyleFlag indicating which style attributes to apply
                StyleFlag flag = new StyleFlag { All = true };

                // Apply the style to the defined range
                targetRange.ApplyStyle(gradientStyle, flag);

                // Optional label so the file is not empty
                sheet.Cells["B2"].PutValue("Gradient Fill (Accent3 → Accent4)");

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
