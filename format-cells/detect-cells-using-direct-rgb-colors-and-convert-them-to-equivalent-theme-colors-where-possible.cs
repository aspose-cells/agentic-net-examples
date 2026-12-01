// Title: Replace direct RGB cell colors with theme colors in an Excel workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# convert cell foreground RGB to theme color | replace Excel cell background RGB with theme color using Aspose.Cells | build theme color dictionary from workbook and update cell styles in .NET
// Tags: rgb to themecolor conversion Aspose.Cells | cell style theme color replacement C# | excel workbook theme color mapping Aspose | foreground and background theme color update .NET | solid pattern enforcement after theme color change

using System;
using System.Collections.Generic;
using System.Drawing;
using Aspose.Cells;

namespace ThemeColorConverter
{
    // The example loads an Excel workbook, creates a dictionary that maps each theme color's RGB value to its ThemeColorType, then iterates through all used cells. For each cell it checks the ForegroundColor and BackgroundColor; if either matches a theme RGB value, the code replaces the direct RGB color with a ThemeColor (tint 0), clears the original RGB value, ensures a solid fill pattern, and applies the updated style. Finally, the workbook is saved and the number of converted cells is reported.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            string inputPath = args.Length > 0 ? args[0] : "Input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "Output_Converted.xlsx";

            // Load the workbook
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook: {inputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook \"{inputPath}\": {ex.Message}");
                return;
            }

            // Build a map of theme colors (RGB -> ThemeColorType)
            var themeColorMap = new Dictionary<int, ThemeColorType>();
            foreach (ThemeColorType type in Enum.GetValues(typeof(ThemeColorType)))
            {
                try
                {
                    Color themeColor = workbook.GetThemeColor(type);
                    themeColorMap[themeColor.ToArgb()] = type;
                }
                catch
                {
                    // Some ThemeColorType values may not be supported in older files; ignore them.
                }
            }

            int totalConverted = 0;

            // Iterate through all worksheets
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Use the used range to limit iteration
                var cells = sheet.Cells;
                var maxRow = cells.MaxDataRow;
                var maxCol = cells.MaxDataColumn;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = cells[row, col];
                        if (cell == null) continue;

                        Style style = cell.GetStyle();
                        bool styleChanged = false;

                        // ----- Foreground (font) color -----
                        // ForegroundColor is the direct RGB color used for the cell's pattern foreground.
                        // If the cell uses a solid pattern, this also influences the font color when no
                        // explicit Font.ThemeColor is set. We treat it as a candidate for conversion.
                        Color fgColor = style.ForegroundColor;
                        if (fgColor != Color.Empty && themeColorMap.TryGetValue(fgColor.ToArgb(), out ThemeColorType fgThemeType))
                        {
                            // Replace with theme color (tint = 0)
                            style.ForegroundThemeColor = new ThemeColor(fgThemeType, 0);
                            // Clear the direct RGB to avoid ambiguity
                            style.ForegroundColor = Color.Empty;
                            styleChanged = true;
                        }

                        // ----- Background color -----
                        Color bgColor = style.BackgroundColor;
                        if (bgColor != Color.Empty && themeColorMap.TryGetValue(bgColor.ToArgb(), out ThemeColorType bgThemeType))
                        {
                            style.BackgroundThemeColor = new ThemeColor(bgThemeType, 0);
                            style.BackgroundColor = Color.Empty;
                            styleChanged = true;
                        }

                        // Ensure the pattern is solid when we have a theme color, otherwise the color may not be visible.
                        if (styleChanged && style.Pattern == BackgroundType.None)
                        {
                            style.Pattern = BackgroundType.Solid;
                        }

                        if (styleChanged)
                        {
                            cell.SetStyle(style);
                            totalConverted++;
                        }
                    }
                }
            }

            // Save the modified workbook
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Conversion complete. Cells converted: {totalConverted}");
                Console.WriteLine($"Saved workbook to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook \"{outputPath}\": {ex.Message}");
            }
        }
    }
}
