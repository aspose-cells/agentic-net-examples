// Title: Create an Excel file that lists all Aspose.Cells ThemeColorType names with their hexadecimal RGB values using C#
// Common Searches: how to export Aspose.Cells ThemeColorType enum values to an Excel worksheet in C# | C# generate a theme color palette with hex codes using Aspose.Cells | retrieve workbook theme colors and write #RRGGBB strings with Aspose.Cells | apply a theme color as cell background style in Aspose.Cells C# | auto‑fit columns after populating data in an Aspose.Cells worksheet
// Tags: export ThemeColorType enum to Excel Aspose.Cells | convert System.Drawing.Color to hex string C# | apply solid background color style Aspose.Cells | auto‑fit worksheet columns Aspose.Cells | generate theme color palette Excel C#

using System;
using System.Drawing;
using Aspose.Cells;

// The example creates a new workbook, adds a worksheet named "Theme Summary", writes headers for theme color name and hexadecimal value, iterates through every ThemeColorType enum entry, obtains each theme color via workbook.GetThemeColor, formats it as a #RRGGBB string, writes the name and hex code to the sheet, optionally sets the hex cell's background to the actual color, auto‑fits the columns, and saves the file as ThemeSummary.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Initialize a new workbook
            Workbook workbook = new Workbook();

            // Add a new worksheet for the summary
            int sheetIndex = workbook.Worksheets.Add();
            Worksheet summarySheet = workbook.Worksheets[sheetIndex];
            summarySheet.Name = "Theme Summary";

            // Get the cells collection of the summary sheet
            Cells cells = summarySheet.Cells;

            // Write header row
            cells["A1"].PutValue("Theme Color Name");
            cells["B1"].PutValue("Hexadecimal Value");

            // Apply a bold style to the header
            Style headerStyle = workbook.CreateStyle();
            headerStyle.Font.IsBold = true;
            headerStyle.Font.Size = 12;
            headerStyle.ForegroundColor = Color.Black;
            headerStyle.Pattern = BackgroundType.Solid;
            StyleFlag headerFlag = new StyleFlag { Font = true };
            cells["A1"].SetStyle(headerStyle, headerFlag);
            cells["B1"].SetStyle(headerStyle, headerFlag);

            // Iterate over all ThemeColorType enum values
            int row = 2; // start from second row
            foreach (ThemeColorType type in Enum.GetValues(typeof(ThemeColorType)))
            {
                // Retrieve the theme color as a System.Drawing.Color
                Color themeColor = workbook.GetThemeColor(type);

                // Convert the color to hexadecimal string (e.g., #RRGGBB)
                string hex = $"#{themeColor.R:X2}{themeColor.G:X2}{themeColor.B:X2}";

                // Write the name and hex value into the sheet
                cells[$"A{row}"].PutValue(type.ToString());
                cells[$"B{row}"].PutValue(hex);

                // Optional: apply the actual color as background to the hex cell for visual reference
                Style colorStyle = workbook.CreateStyle();
                colorStyle.ForegroundColor = themeColor;
                colorStyle.Pattern = BackgroundType.Solid;
                cells[$"B{row}"].SetStyle(colorStyle);

                row++;
            }

            // Auto-fit columns for better readability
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
