using System;
using System.Drawing;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Path where the resulting workbook will be saved
        const string outputPath = "CustomThemeDemo.xlsx";

        try
        {
            // 1. Create a new workbook (contains a default theme)
            Workbook workbook = new Workbook();

            // 2. Prepare a full theme color array (12 entries) based on the current theme
            //    and replace Accent1 and Accent2 with custom RGB values.
            Color[] themeColors = new Color[12];

            // Fill the array with the existing theme colors
            themeColors[0] = workbook.GetThemeColor(ThemeColorType.Background1);
            themeColors[1] = workbook.GetThemeColor(ThemeColorType.Text1);
            themeColors[2] = workbook.GetThemeColor(ThemeColorType.Background2);
            themeColors[3] = workbook.GetThemeColor(ThemeColorType.Text2);
            themeColors[4] = Color.FromArgb(255, 102, 0);   // Custom Accent1 (Orange)
            themeColors[5] = Color.FromArgb(0, 102, 204);   // Custom Accent2 (Blue)
            themeColors[6] = workbook.GetThemeColor(ThemeColorType.Accent3);
            themeColors[7] = workbook.GetThemeColor(ThemeColorType.Accent4);
            themeColors[8] = workbook.GetThemeColor(ThemeColorType.Accent5);
            themeColors[9] = workbook.GetThemeColor(ThemeColorType.Accent6);
            themeColors[10] = workbook.GetThemeColor(ThemeColorType.Hyperlink);
            themeColors[11] = workbook.GetThemeColor(ThemeColorType.FollowedHyperlink);

            // 3. Apply the custom theme to the workbook
            workbook.CustomTheme("MyCustomTheme", themeColors);

            // 4. Demonstrate the new theme colors in the worksheet
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Header cell using Accent1 as font color
            Cell header = cells["A1"];
            header.PutValue("Accent1 Font Color");
            Style headerStyle = workbook.CreateStyle();
            headerStyle.Font.ThemeColor = new ThemeColor(ThemeColorType.Accent1, 0.0);
            headerStyle.Font.Size = 12;
            headerStyle.Font.IsBold = true;
            header.SetStyle(headerStyle);

            // Cell using Accent2 as background fill
            Cell bgCell = cells["A3"];
            bgCell.PutValue("Accent2 Background");
            Style bgStyle = workbook.CreateStyle();
            bgStyle.Pattern = BackgroundType.Solid;
            bgStyle.BackgroundThemeColor = new ThemeColor(ThemeColorType.Accent2, 0.0);
            bgCell.SetStyle(bgStyle);

            // Save the workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while creating the custom theme workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}