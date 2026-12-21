// Title: Replace direct RGB cell colors with matching theme colors in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells convert cell font RGB color to theme color | replace Excel cell fill RGB with theme color using Aspose.Cells .NET | detect cells that use direct RGB colors and map them to workbook theme colors Aspose | Aspose.Cells get theme color from RGB and update cell style in C# | convert background RGB colors to theme colors in an XLSX file with Aspose.Cells
// Tags: convert rgb to themecolor Aspose.Cells | cell style color replacement .NET | Workbook.GetThemeColor usage | theme color mapping for Excel cells | solid fill pattern enforcement Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using System.Collections.Generic;

// The example loads an XLSX workbook, iterates over all used cells, and checks each cell's font, fill (foreground), and background colors. When a color is defined directly as an RGB value that matches one of the workbook's theme colors (retrieved via Workbook.GetThemeColor), the code replaces the RGB color with the corresponding ThemeColor (no tint), clears the explicit RGB value, and ensures a solid fill pattern so the color is visible. The modified workbook is then saved to a new file.
class Program
{
    static ThemeColorType? FindMatchingThemeColor(Color rgb, Workbook wb)
    {
        foreach (ThemeColorType type in Enum.GetValues(typeof(ThemeColorType)))
        {
            // GetThemeColor returns the actual Color for the given theme type.
            Color themeColor = wb.GetThemeColor(type);
            if (themeColor.ToArgb() == rgb.ToArgb())
            {
                return type;
            }
        }
        return null;
    }

    static void Main(string[] args)
    {
        // Input and output file paths (adjust as needed)
        string inputPath = "input.xlsx";
        string outputPath = "output_converted.xlsx";

        // Load the workbook
        Workbook workbook;
        try
        {
            workbook = new Workbook(inputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to load workbook \"{inputPath}\": {ex.Message}");
            return;
        }

        // Process each worksheet
        foreach (Worksheet sheet in workbook.Worksheets)
        {
            Cells cells = sheet.Cells;
            // Iterate through all used cells to avoid scanning the entire grid
            foreach (Cell cell in cells)
            {
                Style style = cell.GetStyle();

                // ----- Foreground (font) color conversion -----
                // If the style already uses a theme color, skip
                if (style.Font.ThemeColor == null && style.Font.Color != Color.Empty)
                {
                    ThemeColorType? match = FindMatchingThemeColor(style.Font.Color, workbook);
                    if (match.HasValue)
                    {
                        // Replace direct RGB with theme color (no tint)
                        style.Font.ThemeColor = new ThemeColor(match.Value, 0);
                        // Clear the explicit RGB to avoid confusion
                        style.Font.Color = Color.Empty;
                        Console.WriteLine($"Cell {cell.Name}: Foreground RGB {style.Font.Color} converted to ThemeColor {match.Value}");
                    }
                }

                // ----- Cell foreground (fill) color conversion -----
                // ForegroundThemeColor is used for cell fill when Pattern is not None
                if (style.ForegroundThemeColor == null && style.ForegroundColor != Color.Empty)
                {
                    ThemeColorType? match = FindMatchingThemeColor(style.ForegroundColor, workbook);
                    if (match.HasValue)
                    {
                        style.ForegroundThemeColor = new ThemeColor(match.Value, 0);
                        style.ForegroundColor = Color.Empty; // clear direct color
                        // Ensure the pattern is solid so the fill is visible
                        if (style.Pattern == BackgroundType.None)
                            style.Pattern = BackgroundType.Solid;
                        Console.WriteLine($"Cell {cell.Name}: Fill RGB {style.ForegroundColor} converted to ThemeColor {match.Value}");
                    }
                }

                // ----- Cell background (border) color conversion -----
                // BackgroundThemeColor works similarly for background (used with Pattern)
                if (style.BackgroundThemeColor == null && style.BackgroundColor != Color.Empty)
                {
                    ThemeColorType? match = FindMatchingThemeColor(style.BackgroundColor, workbook);
                    if (match.HasValue)
                    {
                        style.BackgroundThemeColor = new ThemeColor(match.Value, 0);
                        style.BackgroundColor = Color.Empty;
                        if (style.Pattern == BackgroundType.None)
                            style.Pattern = BackgroundType.Solid;
                        Console.WriteLine($"Cell {cell.Name}: Background RGB {style.BackgroundColor} converted to ThemeColor {match.Value}");
                    }
                }

                // Apply the possibly modified style back to the cell
                cell.SetStyle(style);
            }
        }

        // Save the modified workbook
        try
        {
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }
}
