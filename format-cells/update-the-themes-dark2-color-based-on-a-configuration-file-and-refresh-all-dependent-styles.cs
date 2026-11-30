// Title: Change Excel workbook Accent2 (Dark2) theme color from a JSON file and refresh dependent styles using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set workbook theme Accent2 color from JSON configuration | How to update Excel theme Dark2 color programmatically with Aspose.Cells | Refresh cell styles after changing theme color in an Aspose.Cells workbook | Load custom theme colors from a JSON file and apply to an Excel file using Aspose.Cells | C# example for changing Excel theme color and reapplying styles with Aspose.Cells
// Tags: set workbook theme color Aspose.Cells | load theme color from JSON C# | refresh dependent cell styles Aspose.Cells | apply custom Dark2 accent color Excel | Aspose.Cells theme color update example

using System;
using System.IO;
using System.Drawing;
using System.Text.Json;
using Aspose.Cells;

namespace ThemeColorUpdater
{
    // The sample reads a JSON configuration to obtain a Dark2 color value, converts it to a System.Drawing.Color, loads a source Excel workbook, sets the workbook's Accent2 (mapped from Dark2) theme color via Aspose.Cells, iterates through all cells to reapply styles that reference the updated theme color, and saves the modified workbook to a destination file.
    class Program
    {
        // Simple POCO to deserialize configuration
        private class ThemeConfig
        {
            public string? Dark2 { get; set; }
        }

        static void Main(string[] args)
        {
            // Expected arguments:
            // 0 - path to configuration file (JSON)
            // 1 - path to source workbook
            // 2 - path to destination workbook
            if (args.Length < 3)
            {
                Console.WriteLine("Usage: ThemeColorUpdater <config.json> <source.xlsx> <dest.xlsx>");
                return;
            }

            string configPath = args[0];
            string sourcePath = args[1];
            string destPath = args[2];

            // Validate files
            if (!File.Exists(configPath))
            {
                Console.WriteLine($"Configuration file not found: {configPath}");
                return;
            }

            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Source workbook not found: {sourcePath}");
                return;
            }

            // Load configuration
            ThemeConfig config;
            try
            {
                string json = File.ReadAllText(configPath);
                config = JsonSerializer.Deserialize<ThemeConfig>(json, new JsonSerializerOptions
                {
                    PropertyNameCaseInsensitive = true
                });

                if (config == null || string.IsNullOrWhiteSpace(config.Dark2))
                {
                    Console.WriteLine("Configuration file does not contain a valid 'Dark2' color value.");
                    return;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to read or parse configuration file: {ex.Message}");
                return;
            }

            // Convert color string (e.g., \"#FF112233\" or \"Red\") to System.Drawing.Color
            Color dark2Color;
            try
            {
                dark2Color = ColorTranslator.FromHtml(config.Dark2);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Invalid color format for Dark2: {config.Dark2}. Error: {ex.Message}");
                return;
            }

            // Load workbook
            Workbook workbook;
            try
            {
                workbook = new Workbook(sourcePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }

            // Update the theme's Dark2 color (mapped to Accent2 in Aspose.Cells)
            try
            {
                workbook.SetThemeColor(ThemeColorType.Accent2, dark2Color);
                Console.WriteLine($"Theme color Accent2 (mapped from Dark2) set to {dark2Color}.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error setting theme color: {ex.Message}");
                return;
            }

            // Refresh all dependent styles
            try
            {
                RefreshDependentStyles(workbook);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error refreshing dependent styles: {ex.Message}");
                return;
            }

            // Save the updated workbook
            try
            {
                workbook.Save(destPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to {destPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }

        /// <param name="workbook">The workbook whose styles need refreshing.</param>
        private static void RefreshDependentStyles(Workbook workbook)
        {
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;
                int maxRow = cells.MaxDataRow;
                int maxCol = cells.MaxDataColumn;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = cells[row, col];
                        if (cell == null) continue;

                        Style style = cell.GetStyle();

                        bool usesTargetTheme = false;

                        ThemeColor bgTheme = style.BackgroundThemeColor;
                        if (bgTheme != null && bgTheme.ColorType == ThemeColorType.Accent2)
                            usesTargetTheme = true;

                        ThemeColor fgTheme = style.ForegroundThemeColor;
                        if (fgTheme != null && fgTheme.ColorType == ThemeColorType.Accent2)
                            usesTargetTheme = true;

                        ThemeColor fontTheme = style.Font.ThemeColor;
                        if (fontTheme != null && fontTheme.ColorType == ThemeColorType.Accent2)
                            usesTargetTheme = true;

                        if (usesTargetTheme)
                        {
                            // Re-apply the same style to force the theme color update
                            cell.SetStyle(style);
                        }
                    }
                }
            }

            Console.WriteLine("Dependent styles refreshed.");
        }
    }
}
