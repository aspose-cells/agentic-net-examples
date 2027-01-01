// Title: Create a custom Excel theme that swaps Dark1 (Background1) and Light1 (Text1) colors with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# swap Background1 and Text1 theme colors in an XLSX workbook | How to create and apply a custom theme with swapped Dark1 and Light1 colors using Aspose.Cells .NET | Programmatically change Excel theme colors Dark1 Light1 with Aspose.Cells API | CustomTheme method example for swapping theme colors in C# | Apply swapped theme colors to cell styles using Aspose.Cells for .NET
// Tags: Aspose.Cells custom theme creation | swap Dark1 Light1 colors C# | Excel workbook theme modification Aspose | apply custom theme to cells Aspose.Cells | theme color array manipulation .NET

using System;
using System.Drawing;
using Aspose.Cells;

namespace AsposeCellsThemeSwap
{
    // The sample creates a new workbook, reads the 12 default theme colors, exchanges the Background1 (Dark1) and Text1 (Light1) entries, and applies the modified palette as a custom theme named "SwappedDarkLightTheme" via the CustomTheme method. It then demonstrates the swapped colors by styling a header cell with the new Text1 color for the font and a data cell with the new Background1 color for the fill, before saving the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook (empty)
            Workbook workbook = new Workbook();

            // Retrieve the current theme colors
            // Order required by CustomTheme:
            // 0-Background1 (Dark1), 1-Text1 (Light1), 2-Background2, 3-Text2,
            // 4-Accent1, 5-Accent2, 6-Accent3, 7-Accent4,
            // 8-Accent5, 9-Accent6, 10-Hyperlink, 11-FollowedHyperlink
            Color[] themeColors = new Color[12];
            themeColors[0] = workbook.GetThemeColor(ThemeColorType.Background1);
            themeColors[1] = workbook.GetThemeColor(ThemeColorType.Text1);
            themeColors[2] = workbook.GetThemeColor(ThemeColorType.Background2);
            themeColors[3] = workbook.GetThemeColor(ThemeColorType.Text2);
            themeColors[4] = workbook.GetThemeColor(ThemeColorType.Accent1);
            themeColors[5] = workbook.GetThemeColor(ThemeColorType.Accent2);
            themeColors[6] = workbook.GetThemeColor(ThemeColorType.Accent3);
            themeColors[7] = workbook.GetThemeColor(ThemeColorType.Accent4);
            themeColors[8] = workbook.GetThemeColor(ThemeColorType.Accent5);
            themeColors[9] = workbook.GetThemeColor(ThemeColorType.Accent6);
            themeColors[10] = workbook.GetThemeColor(ThemeColorType.Hyperlink);
            themeColors[11] = workbook.GetThemeColor(ThemeColorType.FollowedHyperlink);

            // Swap Dark1 (Background1) and Light1 (Text1)
            Color temp = themeColors[0];
            themeColors[0] = themeColors[1];
            themeColors[1] = temp;

            // Apply the custom theme with swapped colors
            try
            {
                workbook.CustomTheme("SwappedDarkLightTheme", themeColors);
                Console.WriteLine("Custom theme applied successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error applying custom theme: " + ex.Message);
                return;
            }

            // Demonstrate the swapped theme by applying theme colors to cells
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Header cell using the (now swapped) Text1 color for font
            Cell header = cells["A1"];
            header.PutValue("Swapped Theme Demo");
            Style headerStyle = workbook.CreateStyle();
            headerStyle.Font.ThemeColor = new ThemeColor(ThemeColorType.Text1, 0); // This will use original Background1 color
            headerStyle.Font.Size = 14;
            headerStyle.Font.IsBold = true;
            header.SetStyle(headerStyle);

            // Data cell using the (now swapped) Background1 color for fill
            Cell data = cells["A3"];
            data.PutValue("Background uses original Light1");
            Style dataStyle = workbook.CreateStyle();
            dataStyle.Pattern = BackgroundType.Solid;
            dataStyle.ForegroundThemeColor = new ThemeColor(ThemeColorType.Background1, 0); // This will use original Text1 color
            data.SetStyle(dataStyle);

            // Save the workbook
            string outputPath = "SwappedThemeDemo.xlsx";
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error saving workbook: " + ex.Message);
            }
        }
    }
}
