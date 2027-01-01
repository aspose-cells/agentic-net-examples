// Title: Programmatically detect and apply a default theme to Excel workbooks with Aspose.Cells for .NET (C#)
// Common Searches: C# code to check if an Excel workbook has a theme using Aspose.Cells | apply a default theme to workbooks missing a theme with Aspose.Cells .NET | batch process Excel files to assign theme colors via Aspose.Cells API | how to set ThemeColorType values in a workbook with Aspose.Cells C# | detect null Workbook.Theme and add a theme in Aspose.Cells
// Tags: detect missing workbook theme Aspose.Cells | apply default theme colors C# | set theme colors using SetThemeColor Aspose.Cells | Workbook.Theme null handling .NET | batch Excel theme assignment Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using System.Drawing;

namespace WorkbookThemeProcessor
{
    // The utility scans a directory for Excel files, loads each workbook with Aspose.Cells, checks whether the Workbook.Theme property is null or empty, and if missing applies a predefined set of ThemeColorType colors via SetThemeColor. The workbook is then saved (overwritten) and formulas are recalculated.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: WorkbookThemeProcessor <folderPath>");
                return;
            }

            string folderPath = args[0];

            if (!Directory.Exists(folderPath))
            {
                Console.WriteLine($"Error: The folder \"{folderPath}\" does not exist.");
                return;
            }

            // Supported Excel extensions
            string[] extensions = new[] { ".xlsx", ".xls", ".xlsb", ".xlsm", ".xlsxml", ".ods", ".csv" };

            string[] files = Directory.GetFiles(folderPath, "*.*", SearchOption.AllDirectories);
            foreach (string file in files)
            {
                if (Array.IndexOf(extensions, Path.GetExtension(file).ToLowerInvariant()) < 0)
                    continue; // Skip non‑Excel files

                if (!File.Exists(file))
                {
                    Console.WriteLine($"  Skipping missing file: {file}");
                    continue;
                }

                try
                {
                    Console.WriteLine($"Processing workbook: {file}");
                    Workbook wb = new Workbook(file);

                    // Detect missing theme and apply default if needed
                    if (IsThemeMissing(wb))
                    {
                        Console.WriteLine("  Theme missing – applying default theme.");
                        ApplyDefaultTheme(wb);

                        // Save the workbook back (overwrite)
                        wb.Save(file);
                        Console.WriteLine("  Default theme applied and workbook saved.");
                    }
                    else
                    {
                        Console.WriteLine("  Theme already present – no action required.");
                    }

                    // Example additional processing: recalculate formulas
                    wb.CalculateFormula();
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"  Error processing \"{file}\": {ex.Message}");
                }
            }

            Console.WriteLine("Processing completed.");
        }

        private static bool IsThemeMissing(Workbook wb)
        {
            // The Theme property may be null for workbooks created programmatically.
            // For loaded workbooks, an empty string indicates no theme.
            return string.IsNullOrWhiteSpace(wb.Theme);
        }

        private static void ApplyDefaultTheme(Workbook wb)
        {
            // Define default colors for supported ThemeColorType values.
            var defaultThemeColors = new (ThemeColorType type, Color color)[]
            {
                // Accent colors
                (ThemeColorType.Accent1, Color.FromArgb(0, 112, 192)),
                (ThemeColorType.Accent2, Color.FromArgb(255, 192, 0)),
                (ThemeColorType.Accent3, Color.FromArgb(112, 173, 71)),
                (ThemeColorType.Accent4, Color.FromArgb(255, 0, 0)),
                (ThemeColorType.Accent5, Color.FromArgb(0, 176, 80)),
                (ThemeColorType.Accent6, Color.FromArgb(112, 48, 160)),
                // Hyperlink colors
                (ThemeColorType.Hyperlink, Color.FromArgb(0, 0, 255)),
                (ThemeColorType.FollowedHyperlink, Color.FromArgb(128, 0, 128)),
                // Text and background colors (available in newer versions)
                (ThemeColorType.Text1, Color.FromArgb(0, 0, 0)),
                (ThemeColorType.Text2, Color.FromArgb(255, 255, 255)),
                (ThemeColorType.Background1, Color.FromArgb(255, 255, 255)),
                (ThemeColorType.Background2, Color.FromArgb(242, 242, 242))
            };

            foreach (var (type, color) in defaultThemeColors)
            {
                try
                {
                    wb.SetThemeColor(type, color);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"    Warning: Unable to set theme color {type}: {ex.Message}");
                }
            }

            // Note: Workbook.Theme is read‑only; no need to assign a name.
        }
    }
}
