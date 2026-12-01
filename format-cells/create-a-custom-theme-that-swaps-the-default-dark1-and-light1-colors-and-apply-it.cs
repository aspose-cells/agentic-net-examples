// Title: Create a custom Excel theme that swaps Dark1 (Background1) and Light1 (Text1) colors using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# swap Dark1 and Light1 theme colors | How to create a custom Excel theme with swapped colors using .NET | Programmatically replace default theme colors in an XLSX file with Aspose.Cells | Using CustomTheme API to change Excel theme palette in C# | Apply a custom theme after swapping Background1 and Text1 in Aspose.Cells
// Tags: Aspose.Cells CustomTheme method | exchange Dark1 Light1 theme colors | custom Excel theme generation .NET | modify Excel theme palette programmatically | apply custom theme to workbook

using System;
using System.Drawing;
using Aspose.Cells;

// The example creates a new workbook, retrieves the 12 theme colors, exchanges the Background1 (Dark1) and Text1 (Light1) colors, defines a custom theme with the modified palette via the CustomTheme API, applies it to the workbook, demonstrates the swapped colors on sample cells, and saves the file as an XLSX workbook.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (you can also load an existing file)
            Workbook workbook = new Workbook();

            // Retrieve the current theme colors (12 colors required by CustomTheme)
            // Index mapping according to Aspose.Cells documentation:
            // 0 - Background1 (Dark1)
            // 1 - Text1       (Light1)
            // 2 - Background2 (Dark2)
            // 3 - Text2       (Light2)
            // 4 - Accent1
            // 5 - Accent2
            // 6 - Accent3
            // 7 - Accent4
            // 8 - Accent5
            // 9 - Accent6
            //10 - Hyperlink
            //11 - FollowedHyperlink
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

            // Swap Dark1 (Background1) with Light1 (Text1)
            Color temp = themeColors[0];
            themeColors[0] = themeColors[1];
            themeColors[1] = temp;

            // Apply the custom theme with the swapped colors
            workbook.CustomTheme("SwappedDarkLightTheme", themeColors);

            // Demonstrate the new theme on a few cells
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Cell with Background1 (now originally Light1) as fill
            Style styleBg = workbook.CreateStyle();
            styleBg.Pattern = BackgroundType.Solid;
            styleBg.ForegroundColor = workbook.GetThemeColor(ThemeColorType.Background1); // swapped
            cells["A1"].PutValue("Background1 (Swapped)");
            cells["A1"].SetStyle(styleBg);

            // Cell with Text1 (now originally Dark1) as font color
            Style styleFont = workbook.CreateStyle();
            styleFont.Font.ThemeColor = new ThemeColor(ThemeColorType.Text1, 0);
            cells["A2"].PutValue("Text1 (Swapped)");
            cells["A2"].SetStyle(styleFont);

            // Save the workbook
            string outputPath = "SwappedThemeDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
