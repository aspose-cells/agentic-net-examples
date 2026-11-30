// Title: Create and apply a two‑color vertical gradient to the Accent3 theme color of a cell and verify the fill using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set vertical two‑color gradient on a theme Accent3 cell style | How to use ThemeColor Accent3 with gradient fill in Aspose.Cells for .NET | Verify gradient fill properties of a styled cell in Aspose.Cells C# | Apply custom gradient to a workbook cell using Aspose.Cells theme colors | Retrieve two‑color gradient settings from a cell style with Aspose.Cells
// Tags: apply two‑color gradient to theme accent3 Aspose.Cells | vertical gradient fill style C# | cell style gradient verification Aspose.Cells | theme color gradient background .NET | save workbook with gradient fill Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The example loads an existing workbook (or creates a new one), defines a light‑pink to light‑blue vertical two‑color gradient, creates a style that uses the workbook’s ThemeColor Accent3 as its background, applies the gradient to cell B2, retrieves the cell’s style to output the gradient’s start color, end color, style type and variant for verification, and finally saves the modified workbook as output.xlsx.
class Program
{
    static void Main()
    {
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";

        Workbook workbook;

        // Load existing workbook if it exists; otherwise create a new one.
        try
        {
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                workbook = new Workbook(); // default workbook with one worksheet
                Console.WriteLine($"Input file not found. Created a new workbook.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to load workbook: {ex.Message}");
            workbook = new Workbook();
        }

        // ------------------------------------------------------------
        // 1. Define a two‑color gradient (light pink to light blue).
        // ------------------------------------------------------------
        Color gradientStart = Color.FromArgb(255, 255, 200, 200); // Light pink
        Color gradientEnd   = Color.FromArgb(255, 200, 200, 255); // Light blue
        GradientStyleType gradientStyle = GradientStyleType.Vertical;
        int variant = 1; // Variant 1 corresponds to the first preset in the Fill Effects dialog

        // ------------------------------------------------------------
        // 2. Create a style that uses the theme's Accent3 as its background
        //    and apply the gradient to that style.
        // ------------------------------------------------------------
        Style styleUsingAccent3 = workbook.CreateStyle();
        // Use ThemeColor class to set the theme color (Accent3) with no tint.
        styleUsingAccent3.BackgroundThemeColor = new ThemeColor(ThemeColorType.Accent3, 0);
        styleUsingAccent3.Pattern = BackgroundType.Solid; // solid pattern to show the fill
        styleUsingAccent3.SetTwoColorGradient(gradientStart, gradientEnd, gradientStyle, variant);
        styleUsingAccent3.IsGradient = true; // mark the fill as a gradient

        // Apply the style to a test cell (B2)
        Worksheet sheet = workbook.Worksheets[0];
        Cell testCell = sheet.Cells["B2"];
        testCell.PutValue("Theme Accent3 Gradient");
        testCell.SetStyle(styleUsingAccent3);

        // ------------------------------------------------------------
        // 3. Verify the cell's fill reflects the gradient settings.
        // ------------------------------------------------------------
        try
        {
            Style retrievedStyle = testCell.GetStyle();

            if (retrievedStyle.IsGradient)
            {
                TwoColorGradient gradientInfo = retrievedStyle.GetTwoColorGradientSetting();

                Console.WriteLine("Verification:");
                Console.WriteLine($"  Gradient Start Color : {gradientInfo.Color1}");
                Console.WriteLine($"  Gradient End Color   : {gradientInfo.Color2}");
                Console.WriteLine($"  Gradient Style       : {gradientInfo.GradientStyleType}");
                Console.WriteLine($"  Gradient Variant     : {gradientInfo.Variant}");
            }
            else
            {
                Console.WriteLine("Verification failed: The cell style does not report a gradient fill.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error during verification: {ex.Message}");
        }

        // ------------------------------------------------------------
        // 4. Save the modified workbook.
        // ------------------------------------------------------------
        try
        {
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }
}
