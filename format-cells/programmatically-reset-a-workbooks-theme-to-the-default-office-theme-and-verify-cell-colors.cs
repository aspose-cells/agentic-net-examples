// Title: How to reset an Aspose.Cells workbook to the default Office theme and verify cell foreground theme colors in C#
// Common Searches: Aspose.Cells C# reset workbook theme to default Office theme | copy default theme colors from a fresh workbook using Aspose.Cells | verify cell A1 foreground theme color after resetting workbook theme in C# | how to use SetThemeColor to apply default Office theme in Aspose.Cells | compare resolved RGB color with default theme colors in Aspose.Cells
// Tags: reset workbook theme programmatically Aspose.Cells | apply default Office theme Aspose.Cells | retrieve cell foreground ThemeColor C# | compare theme color with default workbook Aspose.Cells | set theme colors using SetThemeColor Aspose.Cells

using System;
using System.Drawing;
using System.Linq;
using Aspose.Cells;

namespace ResetWorkbookThemeDemo
{
    // The example creates a workbook, applies a ThemeColorType.Accent1 style to cell A1, then resets the workbook's theme to the default Office theme by copying each ThemeColorType from a newly instantiated workbook. It retrieves the cell's foreground ThemeColor, resolves it to an RGB value using the current theme, compares this color with the default theme's color for verification, and finally saves the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a sample workbook and apply a theme color to a cell.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Put some text in A1
                cells["A1"].PutValue("Themed Text");

                // Create a style that uses a theme color (Accent1) for the foreground
                Style style = workbook.CreateStyle();
                style.Pattern = BackgroundType.Solid;
                // Use ThemeColorType.Accent1 with no tint (0.0)
                style.ForegroundThemeColor = new ThemeColor(ThemeColorType.Accent1, 0.0);
                cells["A1"].SetStyle(style);

                Console.WriteLine("Initial cell A1 style applied with ThemeColorType.Accent1.");

                // -----------------------------------------------------------------
                // 2. Reset the workbook's theme to the default Office theme.
                // -----------------------------------------------------------------
                // The default theme can be obtained from a freshly created workbook.
                Workbook defaultThemeWorkbook = new Workbook();

                // Iterate over all ThemeColorType values and copy the default colors.
                foreach (ThemeColorType type in Enum.GetValues(typeof(ThemeColorType)).Cast<ThemeColorType>())
                {
                    // Get the default color for this type from the fresh workbook.
                    Color defaultColor = defaultThemeWorkbook.GetThemeColor(type);
                    // Apply the default color to the target workbook.
                    workbook.SetThemeColor(type, defaultColor);
                }

                Console.WriteLine("Workbook theme has been reset to the default Office theme.");

                // -----------------------------------------------------------------
                // 3. Verify that the cell's theme-based color now matches the default.
                // -----------------------------------------------------------------
                // Retrieve the style of cell A1 after the theme reset.
                Style retrievedStyle = cells["A1"].GetStyle();

                // The cell uses a theme color; get its ThemeColor object.
                ThemeColor cellThemeColor = retrievedStyle.ForegroundThemeColor;

                if (cellThemeColor == null)
                {
                    Console.WriteLine("Cell A1 does not use a theme color for the foreground.");
                }
                else
                {
                    // Resolve the actual RGB color using the workbook's current theme.
                    Color actualColor = workbook.GetThemeColor(cellThemeColor.ColorType);
                    Console.WriteLine($"Cell A1 Foreground Theme Color Type: {cellThemeColor.ColorType}");
                    Console.WriteLine($"Resolved RGB Color after reset: {actualColor}");

                    // For additional verification, compare with the default theme's color.
                    Color expectedDefault = defaultThemeWorkbook.GetThemeColor(cellThemeColor.ColorType);
                    bool colorsMatch = actualColor.ToArgb() == expectedDefault.ToArgb();
                    Console.WriteLine($"Verification against default theme: {(colorsMatch ? "PASS" : "FAIL")}");
                }

                // -----------------------------------------------------------------
                // 4. Save the workbook to verify the result manually if needed.
                // -----------------------------------------------------------------
                string outputPath = "ResetThemeDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Do not hide failures – output the full exception details.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}
