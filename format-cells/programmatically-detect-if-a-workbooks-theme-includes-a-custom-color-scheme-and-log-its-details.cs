// Title: Programmatically detect a custom Excel theme color scheme and log all theme colors using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# how to determine if an Excel workbook uses a custom theme | C# code to list all theme colors from an .xlsx file with Aspose.Cells | Check for non‑default color scheme in an Excel workbook using Aspose.Cells | Compare workbook theme colors to the default Office theme in .NET | Log Excel theme name and color values with Aspose.Cells API
// Tags: detect custom Excel theme Aspose.Cells | retrieve workbook theme colors .NET | compare theme colors to default Office theme | Aspose.Cells GetThemeColor example | log Excel theme details C#

using System;
using System.Drawing;
using System.Collections.Generic;
using Aspose.Cells;

namespace ThemeDetectionDemo
{
    // The example loads an Excel workbook with Aspose.Cells, reads the Theme property, determines whether the theme is custom by name and by comparing each ThemeColorType against the built‑in Office theme, and writes the theme name, a custom‑theme flag, and the hexadecimal values of all twelve theme colors to the console.
    class Program
    {
        // List of ThemeColorType values that constitute a full theme (12 entries)
        private static readonly ThemeColorType[] ThemeColorTypes = new ThemeColorType[]
        {
            ThemeColorType.Background1,
            ThemeColorType.Text1,
            ThemeColorType.Background2,
            ThemeColorType.Text2,
            ThemeColorType.Accent1,
            ThemeColorType.Accent2,
            ThemeColorType.Accent3,
            ThemeColorType.Accent4,
            ThemeColorType.Accent5,
            ThemeColorType.Accent6,
            ThemeColorType.Hyperlink,
            ThemeColorType.FollowedHyperlink
        };

        static void Main(string[] args)
        {
            // Input workbook path – can be passed as first argument or defaulted.
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";

            if (!System.IO.File.Exists(inputPath))
            {
                Console.WriteLine($"Error: File not found – {inputPath}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Retrieve the theme name (if any)
                string themeName = workbook.Theme; // Returns empty string for default theme
                bool isCustomTheme = !string.IsNullOrEmpty(themeName) && !themeName.Equals("Office", StringComparison.OrdinalIgnoreCase);

                Console.WriteLine($"Workbook: {inputPath}");
                Console.WriteLine($"Theme Name: {(string.IsNullOrEmpty(themeName) ? "(default)" : themeName)}");
                Console.WriteLine($"Is Custom Theme: {isCustomTheme}");
                Console.WriteLine();

                // Log all theme colors
                Console.WriteLine("Theme Colors:");
                foreach (ThemeColorType type in ThemeColorTypes)
                {
                    Color color = workbook.GetThemeColor(type);
                    Console.WriteLine($"  {type}: #{color.R:X2}{color.G:X2}{color.B:X2} (A:{color.A})");
                }

                // Additional heuristic: compare against the built‑in default theme colors.
                // If any color differs from the default Office theme, we treat the theme as custom.
                if (!isCustomTheme)
                {
                    bool differs = false;
                    Workbook defaultWorkbook = new Workbook(); // default theme workbook
                    foreach (ThemeColorType type in ThemeColorTypes)
                    {
                        Color current = workbook.GetThemeColor(type);
                        Color @default = defaultWorkbook.GetThemeColor(type);
                        if (!ColorsAreEqual(current, @default))
                        {
                            differs = true;
                            break;
                        }
                    }

                    if (differs)
                    {
                        Console.WriteLine();
                        Console.WriteLine("Detected differences from the default Office theme – treating as a custom color scheme.");
                    }
                    else
                    {
                        Console.WriteLine();
                        Console.WriteLine("No differences from the default Office theme were found.");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        // Helper to compare two System.Drawing.Color values (ignoring alpha if not needed)
        private static bool ColorsAreEqual(Color a, Color b)
        {
            return a.ToArgb() == b.ToArgb();
        }
    }
}
