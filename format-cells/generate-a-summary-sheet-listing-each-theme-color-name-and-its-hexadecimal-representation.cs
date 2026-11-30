// Title: Create an Excel workbook that lists every Aspose.Cells ThemeColorType name with its hexadecimal color code using C#
// Common Searches: C# Aspose.Cells generate sheet with theme color names and hex values | how to export Aspose.Cells ThemeColorType enum to Excel in C# | list all theme colors and their #RRGGBB codes using Aspose.Cells | save theme color palette to Excel workbook with Aspose.Cells C# | convert workbook theme colors to hex strings in Aspose.Cells
// Tags: enumerate ThemeColorType to Excel using Aspose.Cells | write theme color hex values to worksheet C# | apply solid background style based on theme color Aspose.Cells | auto-fit columns after populating data Aspose.Cells | save workbook as Xlsx C# Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;

namespace ThemeColorSummary
{
    // The example creates a new Workbook, adds a worksheet named "Theme Summary", writes header cells for the theme color name and its hexadecimal value, iterates through all ThemeColorType enum entries, retrieves each theme color via GetThemeColor, converts the System.Drawing.Color to a #RRGGBB string, records the name and hex code in successive rows, applies the actual color as a solid background to the hex cell, auto‑fits the columns, and finally saves the file as ThemeSummary.xlsx while handling any exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Add a new worksheet for the summary
                int sheetIndex = workbook.Worksheets.Add();
                Worksheet summarySheet = workbook.Worksheets[sheetIndex];
                summarySheet.Name = "Theme Summary";

                // Get the cells collection
                Cells cells = summarySheet.Cells;

                // Write header row
                cells["A1"].PutValue("Theme Color Name");
                cells["B1"].PutValue("Hexadecimal Value");

                // Apply bold style to header
                Style headerStyle = workbook.CreateStyle();
                headerStyle.Font.IsBold = true;
                headerStyle.Font.Size = 12;
                headerStyle.ForegroundColor = Color.Black;
                headerStyle.Pattern = BackgroundType.Solid;
                StyleFlag flag = new StyleFlag();
                flag.All = true;
                cells["A1"].SetStyle(headerStyle, flag);
                cells["B1"].SetStyle(headerStyle, flag);

                // Iterate over all ThemeColorType enum values
                int row = 2; // start from second row
                foreach (ThemeColorType themeType in Enum.GetValues(typeof(ThemeColorType)))
                {
                    // Retrieve the theme color as a System.Drawing.Color
                    Color themeColor = workbook.GetThemeColor(themeType);

                    // Convert the color to hexadecimal string (e.g., #RRGGBB)
                    string hex = $"#{themeColor.R:X2}{themeColor.G:X2}{themeColor.B:X2}";

                    // Write the name and hex value to the sheet
                    cells[$"A{row}"].PutValue(themeType.ToString());
                    cells[$"B{row}"].PutValue(hex);

                    // Optional: apply the actual color as background to the hex cell for visual aid
                    Style colorStyle = workbook.CreateStyle();
                    colorStyle.ForegroundColor = themeColor;
                    colorStyle.Pattern = BackgroundType.Solid;
                    cells[$"B{row}"].SetStyle(colorStyle, flag);

                    row++;
                }

                // Auto-fit columns for better appearance
                summarySheet.AutoFitColumns();

                // Save the workbook
                string outputPath = "ThemeSummary.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Theme summary workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while generating the theme summary:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
