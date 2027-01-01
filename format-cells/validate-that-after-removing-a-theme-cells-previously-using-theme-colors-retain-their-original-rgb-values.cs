// Title: Ensuring a cell’s explicit RGB color remains unchanged after modifying or removing a custom theme using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# convert theme color to explicit RGB and keep it after theme change | How to make a cell’s foreground color independent of the workbook theme in Aspose.Cells | Validate that cell A1 RGB stays the same after calling SetThemeColor in Aspose.Cells .NET | C# example for preserving cell color when removing a custom theme with Aspose.Cells | Check cell color persistence after changing Accent1 theme color in Aspose.Cells
// Tags: explicit RGB assignment from theme color Aspose.Cells | theme color removal impact on cell style .NET | foregroundthemecolor clearing technique Aspose.Cells | custom theme manipulation workbook Aspose.Cells | cell style color stability after SetThemeColor Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;

// The sample creates a workbook with a custom theme, applies the Accent1 theme color to cell A1, captures the resolved RGB, converts the cell style to use that explicit RGB (removing the theme reference), then changes the workbook's Accent1 theme color. It verifies that the cell's foreground RGB remains the original value despite the theme alteration and saves the workbook for inspection.
class Program
{
    static void Main()
    {
        try
        {
            // ------------------------------------------------------------
            // 1. Create a new workbook and set a known custom theme color
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();

            // Define a custom theme where Accent1 is a distinct color (e.g., dark teal)
            Color[] customColors = new Color[12];
            // Fill with arbitrary colors; only Accent1 (index 4) matters for this test
            for (int i = 0; i < customColors.Length; i++) customColors[i] = Color.White;
            customColors[4] = Color.FromArgb(10, 20, 30); // Accent1 = RGB(10,20,30)

            // Apply the custom theme
            workbook.CustomTheme("TestTheme", customColors);

            // ------------------------------------------------------------
            // 2. Apply a theme color (Accent1) to a cell using ForegroundThemeColor
            // ------------------------------------------------------------
            Worksheet sheet = workbook.Worksheets[0];
            Cell cell = sheet.Cells["A1"];
            cell.PutValue("Theme Color Test");

            // Create a style that uses the theme color (no tint)
            Style style = workbook.CreateStyle();
            style.Pattern = BackgroundType.Solid;
            style.ForegroundThemeColor = new ThemeColor(ThemeColorType.Accent1, 0.0);
            cell.SetStyle(style);

            // Resolve the actual RGB that the theme color maps to at this moment
            Color resolvedRgbBeforeThemeChange = workbook.GetThemeColor(ThemeColorType.Accent1);
            Console.WriteLine($"Resolved RGB before theme change: {resolvedRgbBeforeThemeChange}");

            // ------------------------------------------------------------
            // 3. Convert the cell to use the resolved RGB explicitly
            //    (so it no longer depends on the theme)
            // ------------------------------------------------------------
            Style explicitStyle = cell.GetStyle();
            explicitStyle.ForegroundColor = resolvedRgbBeforeThemeChange; // set explicit RGB
            explicitStyle.ForegroundThemeColor = null;                     // clear theme reference
            cell.SetStyle(explicitStyle);

            // Verify that the explicit color is set correctly
            Color explicitRgb = cell.GetStyle().ForegroundColor;
            Console.WriteLine($"Explicit RGB after conversion: {explicitRgb}");

            // ------------------------------------------------------------
            // 4. Change the workbook theme (simulate "removing" the original theme)
            //    We'll change Accent1 to a completely different color.
            // ------------------------------------------------------------
            workbook.SetThemeColor(ThemeColorType.Accent1, Color.FromArgb(200, 200, 200));
            Color resolvedRgbAfterThemeChange = workbook.GetThemeColor(ThemeColorType.Accent1);
            Console.WriteLine($"Resolved RGB after theme change: {resolvedRgbAfterThemeChange}");

            // ------------------------------------------------------------
            // 5. Validate that the cell's color has NOT changed
            // ------------------------------------------------------------
            Color finalCellRgb = cell.GetStyle().ForegroundColor;

            bool colorsMatch = finalCellRgb.ToArgb() == resolvedRgbBeforeThemeChange.ToArgb();

            Console.WriteLine();
            Console.WriteLine("=== Validation Result ===");
            Console.WriteLine($"Cell A1 RGB before theme change : {resolvedRgbBeforeThemeChange}");
            Console.WriteLine($"Cell A1 RGB after theme change  : {finalCellRgb}");
            Console.WriteLine($"Colors match? {colorsMatch}");

            if (!colorsMatch)
            {
                Console.WriteLine("ERROR: The cell's RGB value changed after the theme was altered.");
            }
            else
            {
                Console.WriteLine("SUCCESS: The cell retained its original RGB value after the theme was altered.");
            }

            // ------------------------------------------------------------
            // 6. Save the workbook for manual inspection (optional)
            // ------------------------------------------------------------
            workbook.Save("ThemeRemovalValidation.xlsx");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Exception encountered: {ex.Message}");
        }
    }
}
