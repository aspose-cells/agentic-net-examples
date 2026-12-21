// Title: C# example to validate automatic chart series color update after changing workbook theme accents with Aspose.Cells
// Common Searches: how to check if chart series colors are refreshed after changing workbook theme accents with Aspose.Cells in C# | C# Aspose.Cells example to capture and compare chart series foreground colors before and after SetThemeColor | verify automatic Excel chart color update when workbook theme is modified using Aspose.Cells | retrieve chart series color values in Aspose.Cells .NET and validate theme change effect | sample code for testing chart series color synchronization with workbook theme in Aspose.Cells
// Tags: Aspose.Cells SetThemeColor chart series color refresh | capture chart series foreground color C# Aspose.Cells | validate workbook theme impact on Excel chart colors | column chart default theme accent handling Aspose.Cells | compare chart series colors pre and post theme update

using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace ThemeUpdateChartValidation
{
    // The program creates a workbook with sample data, adds a column chart that uses the default theme colors, records each series' foreground color, changes the workbook's theme accent colors via SetThemeColor, records the colors again, compares the before and after values, and reports whether the chart series colors were automatically updated to reflect the new theme accents.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Paths for the generated files (adjust as needed)
                const string beforeThemePath = "Chart_BeforeThemeUpdate.xlsx";
                const string afterThemePath = "Chart_AfterThemeUpdate.xlsx";

                // 1. Create a new workbook and populate sample data
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Series1");
                cells["C1"].PutValue("Series2");
                cells["D1"].PutValue("Series3");

                // Categories
                cells["A2"].PutValue("Jan");
                cells["A3"].PutValue("Feb");
                cells["A4"].PutValue("Mar");

                // Series data
                cells["B2"].PutValue(10);
                cells["B3"].PutValue(20);
                cells["B4"].PutValue(30);

                cells["C2"].PutValue(15);
                cells["C3"].PutValue(25);
                cells["C4"].PutValue(35);

                cells["D2"].PutValue(12);
                cells["D3"].PutValue(22);
                cells["D4"].PutValue(32);

                // 2. Add a column chart that uses the default theme colors (no explicit color set)
                int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data range for the series (B2:D4) and categories (A2:A4)
                chart.NSeries.Add("B2:D4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // Ensure the series use a solid fill pattern (required to read the actual color)
                foreach (Series ser in chart.NSeries)
                {
                    ser.Area.FillFormat.Pattern = FillPattern.Solid;
                }

                // 3. Capture the initial colors of each series (these are derived from the current theme)
                List<Color> colorsBeforeTheme = new List<Color>();
                foreach (Series ser in chart.NSeries)
                {
                    colorsBeforeTheme.Add(ser.Area.ForegroundColor);
                }

                // Save the workbook before changing the theme (optional, for visual inspection)
                workbook.Save(beforeThemePath);
                Console.WriteLine($"Workbook saved before theme change: {beforeThemePath}");

                // 4. Update the theme accent colors
                workbook.SetThemeColor(ThemeColorType.Accent1, Color.Red);
                workbook.SetThemeColor(ThemeColorType.Accent2, Color.Green);
                workbook.SetThemeColor(ThemeColorType.Accent3, Color.Blue);
                workbook.SetThemeColor(ThemeColorType.Accent4, Color.Orange);
                workbook.SetThemeColor(ThemeColorType.Accent5, Color.Purple);
                workbook.SetThemeColor(ThemeColorType.Accent6, Color.Brown);

                // 5. Capture the colors after the theme update
                List<Color> colorsAfterTheme = new List<Color>();
                foreach (Series ser in chart.NSeries)
                {
                    colorsAfterTheme.Add(ser.Area.ForegroundColor);
                }

                // Save the workbook after the theme change
                workbook.Save(afterThemePath);
                Console.WriteLine($"Workbook saved after theme change: {afterThemePath}");

                // 6. Validate that the series colors have been updated automatically
                bool anyChange = false;
                for (int i = 0; i < colorsBeforeTheme.Count; i++)
                {
                    Color before = colorsBeforeTheme[i];
                    Color after = colorsAfterTheme[i];

                    Console.WriteLine($"Series {i + 1}: Before = {ColorToString(before)}, After = {ColorToString(after)}");

                    if (!before.Equals(after))
                    {
                        anyChange = true;
                    }
                }

                if (anyChange)
                {
                    Console.WriteLine("Validation PASSED: Chart series colors automatically updated to the new theme accents.");
                }
                else
                {
                    Console.WriteLine("Validation FAILED: Chart series colors did NOT change after theme update.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }

        private static string ColorToString(Color color)
        {
            // If the color is empty (no explicit color), indicate it
            if (color.IsEmpty)
                return "Empty";

            return $"ARGB({color.A},{color.R},{color.G},{color.B})";
        }
    }
}
