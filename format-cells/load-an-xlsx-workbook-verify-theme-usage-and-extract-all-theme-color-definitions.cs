using System;
using System.Collections.Generic;
using System.Drawing;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Determine the input file path. If a path is supplied as a command‑line argument use it,
        // otherwise look for a file named "input.xlsx" in the current directory.
        string inputPath = args.Length > 0 ? args[0] : "input.xlsx";

        if (!System.IO.File.Exists(inputPath))
        {
            Console.WriteLine($"Error: File not found – \"{inputPath}\"");
            return;
        }

        try
        {
            // Load the workbook.
            Workbook workbook = new Workbook(inputPath);
            Console.WriteLine($"Workbook loaded successfully: \"{inputPath}\"");

            // -----------------------------------------------------------------
            // 1. Verify whether any cell uses a theme color.
            // -----------------------------------------------------------------
            bool themeUsed = false;
            HashSet<ThemeColorType> usedThemeTypes = new HashSet<ThemeColorType>();

            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;

                // Iterate through all used cells in the worksheet.
                foreach (Cell cell in cells)
                {
                    Style style = cell.GetStyle();

                    // Font theme color.
                    if (style.Font.ThemeColor != null)
                    {
                        themeUsed = true;
                        usedThemeTypes.Add(style.Font.ThemeColor.ColorType);
                    }

                    // Foreground theme color.
                    if (style.ForegroundThemeColor != null)
                    {
                        themeUsed = true;
                        usedThemeTypes.Add(style.ForegroundThemeColor.ColorType);
                    }

                    // Background theme color.
                    if (style.BackgroundThemeColor != null)
                    {
                        themeUsed = true;
                        usedThemeTypes.Add(style.BackgroundThemeColor.ColorType);
                    }
                }
            }

            Console.WriteLine();
            Console.WriteLine($"Theme usage detected: {themeUsed}");
            if (themeUsed)
            {
                Console.WriteLine("Theme color types referenced in the workbook:");
                foreach (ThemeColorType t in usedThemeTypes)
                {
                    Console.WriteLine($"  - {t}");
                }
            }

            // -----------------------------------------------------------------
            // 2. Extract all theme color definitions from the workbook.
            // -----------------------------------------------------------------
            Console.WriteLine();
            Console.WriteLine("All theme color definitions (ThemeColorType => ARGB):");

            // ThemeColorType enum contains many members (Background1, Text1, Accent1, etc.).
            // Iterate over all defined values.
            foreach (ThemeColorType type in Enum.GetValues(typeof(ThemeColorType)))
            {
                // GetThemeColor returns a System.Drawing.Color for the specified type.
                Color themeColor = workbook.GetThemeColor(type);
                Console.WriteLine($"{type}: ARGB({themeColor.A}, {themeColor.R}, {themeColor.G}, {themeColor.B})");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An exception occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}