// Title: Apply a corporate color theme to all Excel workbooks in a network share using Aspose.Cells for .NET
// Common Searches: C# program to set custom theme colors for multiple Excel files on a shared network folder with Aspose.Cells | How to batch update Excel workbook theme colors across a UNC path using Aspose.Cells .NET | Automate applying corporate theme to all .xlsx, .xls, .xlsm and .xlsb files in a directory with Aspose.Cells | Aspose.Cells apply corporate theme to existing cell styles in bulk | Process Excel workbooks recursively on a network share to change default style with Aspose.Cells
// Tags: Aspose.Cells set workbook theme colors | batch apply theme to Excel files C# | process Excel workbooks on network share Aspose | update default style with Aspose.Cells | reapply theme colors to existing cell styles Aspose

using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;

namespace CorporateThemeBatchProcessor
{
    // The C# utility scans a specified network share for Excel workbooks (xlsx, xls, xlsm, xlsb), loads each file with Aspose.Cells, assigns corporate colors to ThemeColorType values, modifies the workbook's default style (font name, size, and theme text color), optionally iterates through all cells to refresh any existing theme‑based styles, and saves the changes back to the original files.
    class Program
    {
        // Define the corporate theme colors (example values – replace with your actual corporate colors)
        private static readonly (ThemeColorType Type, Color Color)[] CorporateThemeColors = new (ThemeColorType, Color)[]
        {
            (ThemeColorType.Accent1, Color.FromArgb(0, 112, 192)),   // Corporate Blue
            (ThemeColorType.Accent2, Color.FromArgb(255, 192, 0)),   // Corporate Gold
            (ThemeColorType.Accent3, Color.FromArgb(112, 173, 71)),  // Corporate Green
            (ThemeColorType.Accent4, Color.FromArgb(255, 0, 0)),     // Corporate Red
            (ThemeColorType.Accent5, Color.FromArgb(191, 191, 191)), // Corporate Gray
            (ThemeColorType.Accent6, Color.FromArgb(0, 176, 80))     // Corporate Lime
        };

        static void Main(string[] args)
        {
            // Expect the network share path as the first argument; otherwise use a hard‑coded example.
            string networkSharePath = args.Length > 0 ? args[0] : @"\\ServerName\SharedFolder\ExcelFiles";

            if (!Directory.Exists(networkSharePath))
            {
                Console.WriteLine($"Error: The directory \"{networkSharePath}\" does not exist.");
                return;
            }

            // Supported Excel extensions
            string[] extensions = new[] { "*.xlsx", "*.xls", "*.xlsm", "*.xlsb" };
            var files = new System.Collections.Generic.List<string>();

            foreach (var ext in extensions)
            {
                files.AddRange(Directory.GetFiles(networkSharePath, ext, SearchOption.AllDirectories));
            }

            if (files.Count == 0)
            {
                Console.WriteLine("No Excel workbooks found in the specified directory.");
                return;
            }

            Console.WriteLine($"Found {files.Count} workbook(s). Starting theme application...");

            foreach (var filePath in files)
            {
                try
                {
                    ApplyCorporateTheme(filePath);
                    Console.WriteLine($"Successfully processed: {Path.GetFileName(filePath)}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to process \"{Path.GetFileName(filePath)}\": {ex.Message}");
                }
            }

            Console.WriteLine("Batch processing completed.");
        }

        /// <param name="filePath">Full path to the workbook file.</param>
        private static void ApplyCorporateTheme(string filePath)
        {
            // Load the workbook (auto‑detects format)
            using (Workbook workbook = new Workbook(filePath))
            {
                // 1. Apply corporate theme colors
                foreach (var (type, color) in CorporateThemeColors)
                {
                    workbook.SetThemeColor(type, color);
                }

                // 2. Optionally adjust the default style (font, size, etc.)
                Style defaultStyle = workbook.DefaultStyle;
                defaultStyle.Font.Name = "Calibri";          // Example corporate font
                defaultStyle.Font.Size = 11;                // Example corporate font size
                defaultStyle.Font.ThemeColor = new ThemeColor(ThemeColorType.Text1, 0); // Use theme text color
                workbook.DefaultStyle = defaultStyle;

                // 3. (Optional) Force existing cells to use the new theme colors.
                // This step iterates through all cells and updates the style where a theme color is used.
                // It is safe but may be time‑consuming for very large workbooks.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;
                    // Iterate only through the used range to reduce overhead
                    var maxRow = cells.MaxDataRow;
                    var maxCol = cells.MaxDataColumn;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];
                            if (cell == null) continue;

                            Style style = cell.GetStyle();

                            // Update font theme color if it was set to a theme color
                            if (style.Font.ThemeColor != null)
                            {
                                // Re‑assign to trigger the workbook's current theme
                                style.Font.ThemeColor = new ThemeColor(style.Font.ThemeColor.ColorType, style.Font.ThemeColor.Tint);
                            }

                            // Update foreground/background theme colors similarly
                            if (style.ForegroundThemeColor != null)
                            {
                                style.ForegroundThemeColor = new ThemeColor(style.ForegroundThemeColor.ColorType, style.ForegroundThemeColor.Tint);
                            }

                            if (style.BackgroundThemeColor != null)
                            {
                                style.BackgroundThemeColor = new ThemeColor(style.BackgroundThemeColor.ColorType, style.BackgroundThemeColor.Tint);
                            }

                            cell.SetStyle(style);
                        }
                    }
                }

                // 4. Save the workbook back to the original location.
                // The Save method infers the format from the file extension.
                workbook.Save(filePath);
            }
        }
    }
}
