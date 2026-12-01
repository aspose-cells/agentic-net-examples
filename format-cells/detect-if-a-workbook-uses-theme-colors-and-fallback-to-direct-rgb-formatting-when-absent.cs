// Title: How to replace Excel theme colors with explicit RGB values in a .NET workbook using Aspose.Cells
// Common Searches: Aspose.Cells C# replace theme color with RGB in existing workbook | detect cells using theme colors and convert to solid RGB colors Aspose.Cells | remove theme color references from cell styles programmatically in .NET | convert Excel theme-based foreground and background colors to direct RGB using Aspose.Cells | save workbook after converting theme colors to RGB only when changes exist
// Tags: theme color to RGB conversion Aspose.Cells | cell style theme detection C# | foreground theme color replacement .NET | background theme color solid fill Aspose.Cells | Workbook.GetThemeColor example

using System;
using System.Drawing;
using Aspose.Cells;

// The example loads an Excel workbook with Aspose.Cells, iterates through every cell, checks for ForegroundThemeColor and BackgroundThemeColor, replaces any detected theme colors with their corresponding RGB values obtained via Workbook.GetThemeColor, clears the theme references, ensures a solid fill pattern for background colors, and saves the workbook only if conversions were performed.
class Program
{
    static void Main(string[] args)
    {
        // Input and output file paths
        string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
        string outputPath = args.Length > 1 ? args[1] : "output_converted.xlsx";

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

        bool anyThemeConverted = false;

        // Iterate through all worksheets
        foreach (Worksheet sheet in workbook.Worksheets)
        {
            Cells cells = sheet.Cells;

            // Iterate through all used cells in the worksheet
            foreach (Cell cell in cells)
            {
                // Retrieve the current style of the cell
                Style style = cell.GetStyle();

                bool styleChanged = false;

                // ----- Foreground (font) theme color -----
                ThemeColor fgTheme = style.ForegroundThemeColor;
                if (fgTheme != null)
                {
                    // Resolve the actual RGB color from the theme
                    Color themeBaseColor = workbook.GetThemeColor(fgTheme.ColorType);

                    // NOTE: Aspose.Cells does not expose a direct method to apply the tint.
                    // For simplicity we use the base theme color. Advanced implementations
                    // could apply the tint manually using a color‑adjustment algorithm.
                    style.ForegroundColor = themeBaseColor;

                    // Clear the theme reference so the workbook no longer depends on the theme
                    style.ForegroundThemeColor = null;

                    styleChanged = true;
                }

                // ----- Background (fill) theme color -----
                ThemeColor bgTheme = style.BackgroundThemeColor;
                if (bgTheme != null)
                {
                    Color themeBaseColor = workbook.GetThemeColor(bgTheme.ColorType);
                    style.BackgroundColor = themeBaseColor;

                    // Ensure the cell pattern is solid so the background color is visible
                    if (style.Pattern == BackgroundType.None)
                        style.Pattern = BackgroundType.Solid;

                    style.BackgroundThemeColor = null;
                    styleChanged = true;
                }

                // Apply the modified style back to the cell if any change occurred
                if (styleChanged)
                {
                    cell.SetStyle(style);
                    anyThemeConverted = true;
                }
            }
        }

        if (anyThemeConverted)
        {
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved with RGB colors to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
        else
        {
            Console.WriteLine("No theme colors were detected; the workbook was not modified.");
        }
    }
}
