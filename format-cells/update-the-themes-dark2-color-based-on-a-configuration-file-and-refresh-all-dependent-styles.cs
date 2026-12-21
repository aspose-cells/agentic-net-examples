// Title: Change Excel workbook Dark2 theme color from a JSON file and refresh all theme‑dependent styles using Aspose.Cells for .NET
// Common Searches: how to set the Dark2 theme color in an Excel file using Aspose.Cells C# | load theme colors from a JSON configuration and apply to workbook with Aspose.Cells | refresh cell styles after updating an accent color in an Excel workbook using Aspose.Cells | parse hex color string to System.Drawing.Color for Excel theme update in C# | update Excel theme Accent2 color programmatically with Aspose.Cells .NET
// Tags: set theme accent2 color Aspose.Cells | apply json theme configuration C# | refresh dependent styles Aspose.Cells | parse hex color to System.Drawing.Color C# | update excel theme color programmatically .NET

using System;
using System.IO;
using System.Drawing;
using System.Text.Json;
using Aspose.Cells;

namespace ThemeUpdater
{
    // The example reads a JSON file containing a hex value for the Dark2 theme color, converts it to a System.Drawing.Color, loads an existing Excel workbook, sets the theme's Accent2 color (used as Dark2) via SetThemeColor, iterates through all used cells to reapply styles that reference the updated theme color, and saves the modified workbook.
    class Program
    {
        // Configuration model matching the JSON structure.
        private class ThemeConfig
        {
            public string? Dark2 { get; set; }
        }

        static void Main(string[] args)
        {
            // Paths – adjust as needed.
            const string configPath = "themeConfig.json";
            const string inputWorkbookPath = "input.xlsx";
            const string outputWorkbookPath = "output.xlsx";

            try
            {
                // 1. Load configuration.
                if (!File.Exists(configPath))
                {
                    Console.WriteLine($"Configuration file not found: {configPath}");
                    return;
                }

                string json = File.ReadAllText(configPath);
                ThemeConfig? config = JsonSerializer.Deserialize<ThemeConfig>(json);
                if (config == null || string.IsNullOrWhiteSpace(config.Dark2))
                {
                    Console.WriteLine("Invalid configuration – Dark2 color is missing.");
                    return;
                }

                // 2. Convert the hex color string to System.Drawing.Color.
                Color dark2Color = ParseHexColor(config.Dark2);
                Console.WriteLine($"Parsed Dark2 color: {dark2Color}");

                // 3. Load the workbook.
                if (!File.Exists(inputWorkbookPath))
                {
                    Console.WriteLine($"Input workbook not found: {inputWorkbookPath}");
                    return;
                }

                Workbook workbook = new Workbook(inputWorkbookPath);

                // 4. Update the theme's Dark2 color.
                // Aspose.Cells does not expose a Dark2 enum value; Accent2 is the closest equivalent.
                workbook.SetThemeColor(ThemeColorType.Accent2, dark2Color);
                Console.WriteLine("Theme Dark2 (mapped to Accent2) color updated.");

                // 5. Refresh all dependent styles.
                try
                {
                    RefreshStylesUsingThemeColor(workbook, ThemeColorType.Accent2);
                    Console.WriteLine("Dependent styles refreshed.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error while refreshing styles: {ex.Message}");
                }

                // 6. Save the modified workbook.
                workbook.Save(outputWorkbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to: {outputWorkbookPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }

        private static Color ParseHexColor(string hex)
        {
            string clean = hex.Trim().TrimStart('#');

            if (clean.Length == 6) // RGB
            {
                int r = Convert.ToInt32(clean.Substring(0, 2), 16);
                int g = Convert.ToInt32(clean.Substring(2, 2), 16);
                int b = Convert.ToInt32(clean.Substring(4, 2), 16);
                return Color.FromArgb(r, g, b);
            }
            else if (clean.Length == 8) // ARGB
            {
                int a = Convert.ToInt32(clean.Substring(0, 2), 16);
                int r = Convert.ToInt32(clean.Substring(2, 2), 16);
                int g = Convert.ToInt32(clean.Substring(4, 2), 16);
                int b = Convert.ToInt32(clean.Substring(6, 2), 16);
                return Color.FromArgb(a, r, g, b);
            }
            else
            {
                throw new ArgumentException($"Invalid hex color format: {hex}");
            }
        }

        private static void RefreshStylesUsingThemeColor(Workbook workbook, ThemeColorType themeColorType)
        {
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;
                // Iterate over the used range to avoid scanning empty cells.
                int maxRow = cells.MaxDataRow;
                int maxCol = cells.MaxDataColumn;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = cells[row, col];
                        if (cell == null) continue;

                        Style style = cell.GetStyle();

                        bool needsRefresh = false;

                        // Check foreground theme color.
                        ThemeColor? fg = style.ForegroundThemeColor;
                        if (fg != null && fg.ColorType == themeColorType)
                            needsRefresh = true;

                        // Check background theme color.
                        ThemeColor? bg = style.BackgroundThemeColor;
                        if (bg != null && bg.ColorType == themeColorType)
                            needsRefresh = true;

                        // Check font theme color.
                        ThemeColor? font = style.Font.ThemeColor;
                        if (font != null && font.ColorType == themeColorType)
                            needsRefresh = true;

                        if (needsRefresh)
                        {
                            // Re‑apply the same style to force the workbook to recalculate the effective color.
                            cell.SetStyle(style);
                        }
                    }
                }
            }
        }
    }
}
