// Title: How to disable Excel theme usage and convert all themed cell colors to explicit RGB values with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# convert theme colors to RGB in an existing workbook | remove Excel theme colors and save workbook with explicit RGB using Aspose.Cells | apply tint to theme color when converting to RGB with Aspose.Cells .NET | iterate through cells and replace foreground/background/theme colors with RGB in C# | disable workbook theme and export Excel file with solid RGB colors Aspose.Cells
// Tags: Aspose.Cells theme color to RGB mapping | turn off theme processing Aspose.Cells | explicit RGB cell formatting C# | apply Excel theme tint algorithm Aspose.Cells | programmatic cell style color update Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;

namespace ThemeToRgbConverter
{
    // The example loads an Excel workbook, disables theme usage, iterates over every used cell, converts any foreground, background, or font theme colors (including tint adjustments) to their exact RGB equivalents, clears the theme references, applies the updated styles, and saves the workbook with explicit RGB formatting.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output_rgb.xlsx";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found.");
                return;
            }

            Workbook workbook;
            try
            {
                // Load the workbook
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook loaded from \"{inputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }

            // Iterate through all worksheets and cells
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;

                // Determine the used range to avoid iterating over empty cells
                int maxRow = cells.MaxDataRow;
                int maxCol = cells.MaxDataColumn;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = cells[row, col];
                        if (cell == null) continue;

                        // Retrieve the current style
                        Style style = cell.GetStyle();
                        bool styleChanged = false;

                        // ----- Foreground (fill) color -----
                        if (style.ForegroundThemeColor != null)
                        {
                            ThemeColor themeColor = style.ForegroundThemeColor;
                            Color rgb = workbook.GetThemeColor(themeColor.ColorType);
                            rgb = ApplyTint(rgb, themeColor.Tint);
                            style.ForegroundColor = rgb;
                            style.ForegroundThemeColor = null;
                            styleChanged = true;
                        }

                        // ----- Background (fill) color -----
                        if (style.BackgroundThemeColor != null)
                        {
                            ThemeColor themeColor = style.BackgroundThemeColor;
                            Color rgb = workbook.GetThemeColor(themeColor.ColorType);
                            rgb = ApplyTint(rgb, themeColor.Tint);
                            style.BackgroundColor = rgb;
                            style.BackgroundThemeColor = null;
                            styleChanged = true;
                        }

                        // ----- Font color -----
                        if (style.Font != null && style.Font.ThemeColor != null)
                        {
                            ThemeColor themeColor = style.Font.ThemeColor;
                            Color rgb = workbook.GetThemeColor(themeColor.ColorType);
                            rgb = ApplyTint(rgb, themeColor.Tint);
                            style.Font.Color = rgb;
                            style.Font.ThemeColor = null;
                            styleChanged = true;
                        }

                        // Apply the modified style back to the cell
                        if (styleChanged)
                        {
                            cell.SetStyle(style);
                        }
                    }
                }
            }

            // Save the modified workbook
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved with explicit RGB colors to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }

        /// <param name="baseColor">The original theme color.</param>
        /// <param name="tint">Tint value ranging from -1.0 (darken 100%) to 1.0 (lighten 100%).</param>
        /// <returns>A new Color with the tint applied.</returns>
        private static Color ApplyTint(Color baseColor, double tint)
        {
            // Convert to ARGB components as double values [0,1]
            double r = baseColor.R / 255.0;
            double g = baseColor.G / 255.0;
            double b = baseColor.B / 255.0;

            // Apply tint according to Excel's algorithm
            if (tint > 0)
            {
                r = 1 - (1 - r) * (1 - tint);
                g = 1 - (1 - g) * (1 - tint);
                b = 1 - (1 - b) * (1 - tint);
            }
            else if (tint < 0)
            {
                r = r * (1 + tint);
                g = g * (1 + tint);
                b = b * (1 + tint);
            }

            // Clamp values to [0,1] and convert back to byte
            byte R = (byte)Math.Round(Math.Max(0, Math.Min(1, r)) * 255);
            byte G = (byte)Math.Round(Math.Max(0, Math.Min(1, g)) * 255);
            byte B = (byte)Math.Round(Math.Max(0, Math.Min(1, b)) * 255);

            return Color.FromArgb(R, G, B);
        }
    }
}
