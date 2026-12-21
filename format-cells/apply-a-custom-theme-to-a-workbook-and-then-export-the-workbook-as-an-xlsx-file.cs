// Title: Create a custom Excel theme with Aspose.Cells in C# and export the workbook to XLSX
// Common Searches: how to define and apply a custom theme in Aspose.Cells C# | Aspose.Cells C# set custom theme colors for a workbook | save workbook with a custom theme as XLSX using Aspose.Cells | apply accent colors from a custom theme to cell styles in Aspose.Cells | C# example for Workbook.CustomTheme method Aspose.Cells
// Tags: Workbook.CustomTheme method C# | custom theme definition Aspose.Cells | export workbook to XLSX format Aspose.Cells | cell accent styling using theme Aspose.Cells | theme color array creation C#

using System;
using System.Drawing;
using Aspose.Cells;

namespace ApplyCustomThemeDemo
{
    // The sample creates a new Workbook, adds sample data, builds a 12‑color array representing the full theme palette, applies it with Workbook.CustomTheme under a custom name, demonstrates the theme by assigning Accent1 to a font style and Accent2 to a cell fill, and finally saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Demo";

                // Add some sample data
                sheet.Cells["A1"].PutValue("Custom Theme Demonstration");
                sheet.Cells["A2"].PutValue("Header");
                sheet.Cells["B2"].PutValue("Value");
                sheet.Cells["A3"].PutValue("Item 1");
                sheet.Cells["B3"].PutValue(123);
                sheet.Cells["A4"].PutValue("Item 2");
                sheet.Cells["B4"].PutValue(456);

                // Prepare an array of 12 colors for the custom theme
                // Order: Background1, Text1, Background2, Text2, Accent1‑Accent6, Hyperlink, Followed Hyperlink
                Color[] customColors = new Color[]
                {
                    Color.FromArgb(255, 255, 255), // Background1 (white)
                    Color.FromArgb(0, 0, 0),       // Text1 (black)
                    Color.FromArgb(240, 240, 240), // Background2 (light gray)
                    Color.FromArgb(80, 80, 80),    // Text2 (dark gray)
                    Color.FromArgb(0, 112, 192),   // Accent1 (blue)
                    Color.FromArgb(255, 192, 0),   // Accent2 (orange)
                    Color.FromArgb(112, 173, 71),  // Accent3 (green)
                    Color.FromArgb(255, 0, 0),     // Accent4 (red)
                    Color.FromArgb(112, 48, 160),  // Accent5 (purple)
                    Color.FromArgb(0, 176, 80),    // Accent6 (teal)
                    Color.FromArgb(0, 0, 255),     // Hyperlink (blue)
                    Color.FromArgb(128, 0, 128)    // Followed Hyperlink (purple)
                };

                // Apply the custom theme
                string themeName = "MyCustomTheme";
                workbook.CustomTheme(themeName, customColors);
                Console.WriteLine($"Custom theme \"{themeName}\" applied successfully.");

                // Demonstrate the theme by applying an accent color to a cell style
                Style accentStyle = workbook.CreateStyle();
                // Use Accent1 for foreground (font) color
                accentStyle.Font.ThemeColor = new ThemeColor(ThemeColorType.Accent1, 0);
                accentStyle.Font.Size = 12;
                accentStyle.Font.IsBold = true;
                sheet.Cells["A2"].SetStyle(accentStyle);

                // Use Accent2 for background fill
                Style bgStyle = workbook.CreateStyle();
                bgStyle.ForegroundThemeColor = new ThemeColor(ThemeColorType.Accent2, 0);
                bgStyle.Pattern = BackgroundType.Solid;
                sheet.Cells["B2"].SetStyle(bgStyle);

                // Save the workbook as XLSX
                string outputPath = "CustomThemeDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
