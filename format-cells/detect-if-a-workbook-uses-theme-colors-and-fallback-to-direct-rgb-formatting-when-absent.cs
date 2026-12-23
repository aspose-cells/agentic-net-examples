using System;
using System.Drawing;
using Aspose.Cells;

namespace ThemeColorDetector
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (can be passed via command line)
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output_converted.xlsx";

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook: {inputPath}");

                // Process each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    // Iterate through used range (including empty styled cells)
                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];
                            // Get a copy of the cell's style
                            Style style = cell.GetStyle();

                            bool changed = false;

                            // ----- Font Theme Color -----
                            if (style.Font.ThemeColor != null)
                            {
                                ThemeColor fontTheme = style.Font.ThemeColor;
                                Color baseColor = workbook.GetThemeColor(fontTheme.ColorType);
                                Color rgbColor = ApplyTint(baseColor, fontTheme.Tint);
                                style.Font.Color = rgbColor;
                                style.Font.ThemeColor = null; // clear theme reference
                                changed = true;
                                Console.WriteLine($"Cell {cell.Name}: Font theme color converted to RGB.");
                            }

                            // ----- Foreground Theme Color (cell fill) -----
                            if (style.ForegroundThemeColor != null)
                            {
                                ThemeColor fgTheme = style.ForegroundThemeColor;
                                Color baseColor = workbook.GetThemeColor(fgTheme.ColorType);
                                Color rgbColor = ApplyTint(baseColor, fgTheme.Tint);
                                style.ForegroundColor = rgbColor;
                                style.ForegroundThemeColor = null;
                                changed = true;
                                Console.WriteLine($"Cell {cell.Name}: Foreground theme color converted to RGB.");
                            }

                            // ----- Background Theme Color (cell fill) -----
                            if (style.BackgroundThemeColor != null)
                            {
                                ThemeColor bgTheme = style.BackgroundThemeColor;
                                Color baseColor = workbook.GetThemeColor(bgTheme.ColorType);
                                Color rgbColor = ApplyTint(baseColor, bgTheme.Tint);
                                style.BackgroundColor = rgbColor;
                                style.BackgroundThemeColor = null;
                                changed = true;
                                Console.WriteLine($"Cell {cell.Name}: Background theme color converted to RGB.");
                            }

                            // Apply modified style back to the cell if any conversion happened
                            if (changed)
                            {
                                cell.SetStyle(style);
                            }
                        }
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved with RGB colors: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error processing workbook: {ex.Message}");
            }
        }

        /// <summary>
        /// Applies the tint value to a base color.
        /// Positive tint lightens the color, negative tint darkens it.
        /// This follows the Excel tint algorithm approximation.
        /// </summary>
        /// <param name="baseColor">The original theme color.</param>
        /// <param name="tint">Tint value ranging from -1.0 (darken) to 1.0 (lighten).</param>
        /// <returns>Resulting RGB color after applying tint.</returns>
        private static Color ApplyTint(Color baseColor, double tint)
        {
            // Clamp tint to valid range
            if (tint < -1.0) tint = -1.0;
            if (tint > 1.0) tint = 1.0;

            // Convert to double for calculation
            double r = baseColor.R / 255.0;
            double g = baseColor.G / 255.0;
            double b = baseColor.B / 255.0;

            if (tint < 0) // darken
            {
                double factor = 1.0 + tint; // tint is negative
                r *= factor;
                g *= factor;
                b *= factor;
            }
            else // lighten
            {
                r = r + (1.0 - r) * tint;
                g = g + (1.0 - g) * tint;
                b = b + (1.0 - b) * tint;
            }

            // Convert back to 0-255 range and clamp
            int R = (int)Math.Round(Math.Max(0, Math.Min(1, r)) * 255);
            int G = (int)Math.Round(Math.Max(0, Math.Min(1, g)) * 255);
            int B = (int)Math.Round(Math.Max(0, Math.Min(1, b)) * 255);

            return Color.FromArgb(R, G, B);
        }
    }
}