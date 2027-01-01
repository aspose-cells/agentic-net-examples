using System;
using System.Collections.Generic;
using System.Drawing;
using Aspose.Cells;

namespace ThemeConversionDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // -----------------------------------------------------------------
                // 1. Preserve the original theme colors (so we can restore later)
                // -----------------------------------------------------------------
                var originalThemeColors = new Dictionary<ThemeColorType, Color>();
                foreach (ThemeColorType type in Enum.GetValues(typeof(ThemeColorType)))
                {
                    // Some ThemeColorType values are not used in a theme; GetThemeColor will still return a Color.
                    originalThemeColors[type] = workbook.GetThemeColor(type);
                }

                // -----------------------------------------------------------------
                // 2. Disable the theme by converting all themed formatting to explicit colors
                // -----------------------------------------------------------------
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;

                    // Iterate through all used cells only for performance
                    foreach (Cell cell in cells)
                    {
                        // Retrieve the current style of the cell
                        Style style = cell.GetStyle();
                        bool styleChanged = false;

                        // ----- Font Theme Color -----
                        // Font.ThemeColor is a ThemeColor object when the font color is theme‑based.
                        if (style.Font.ThemeColor != null)
                        {
                            ThemeColor fontTheme = style.Font.ThemeColor;
                            Color explicitColor = ApplyTint(workbook.GetThemeColor(fontTheme.ColorType), fontTheme.Tint);
                            style.Font.Color = explicitColor;
                            style.Font.ThemeColor = null; // Remove theme reference
                            styleChanged = true;
                        }

                        // ----- Foreground Theme Color (for patterns, borders, etc.) -----
                        if (style.ForegroundThemeColor != null)
                        {
                            ThemeColor fgTheme = style.ForegroundThemeColor;
                            Color explicitColor = ApplyTint(workbook.GetThemeColor(fgTheme.ColorType), fgTheme.Tint);
                            style.ForegroundColor = explicitColor;
                            style.ForegroundThemeColor = null;
                            styleChanged = true;
                        }

                        // ----- Background Theme Color -----
                        if (style.BackgroundThemeColor != null)
                        {
                            ThemeColor bgTheme = style.BackgroundThemeColor;
                            Color explicitColor = ApplyTint(workbook.GetThemeColor(bgTheme.ColorType), bgTheme.Tint);
                            style.BackgroundColor = explicitColor;
                            style.BackgroundThemeColor = null;
                            styleChanged = true;
                        }

                        // If any change was made, write the style back to the cell
                        if (styleChanged)
                        {
                            cell.SetStyle(style);
                        }
                    }
                }

                // -----------------------------------------------------------------
                // 3. Re‑enable the original theme (restore the theme colors)
                // -----------------------------------------------------------------
                foreach (var kvp in originalThemeColors)
                {
                    workbook.SetThemeColor(kvp.Key, kvp.Value);
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook processed successfully. Saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <summary>
        /// Applies the tint value to a base color.
        /// Aspose.Cells does not expose a direct method for tinting, so this helper
        /// approximates the effect using the standard Excel tint algorithm.
        /// </summary>
        /// <param name="baseColor">The original theme color.</param>
        /// <param name="tint">Tint value ranging from -1.0 (darken) to 1.0 (lighten).</param>
        /// <returns>A new Color with the tint applied.</returns>
        private static Color ApplyTint(Color baseColor, double tint)
        {
            // If tint is zero, return the original color.
            if (Math.Abs(tint) < 0.0001)
                return baseColor;

            // Convert to HSL, apply tint, then convert back.
            // This is a simplified approximation.
            double h, s, l;
            RgbToHsl(baseColor, out h, out s, out l);

            if (tint > 0)
            {
                // Lighten
                l += (1 - l) * tint;
            }
            else
            {
                // Darken
                l *= (1 + tint);
            }

            l = Math.Max(0, Math.Min(1, l));
            return HslToRgb(h, s, l);
        }

        private static void RgbToHsl(Color color, out double h, out double s, out double l)
        {
            double r = color.R / 255.0;
            double g = color.G / 255.0;
            double b = color.B / 255.0;

            double max = Math.Max(r, Math.Max(g, b));
            double min = Math.Min(r, Math.Min(g, b));

            h = s = l = (max + min) / 2.0;

            if (Math.Abs(max - min) < 0.0001)
            {
                h = s = 0; // achromatic
            }
            else
            {
                double d = max - min;
                s = l > 0.5 ? d / (2.0 - max - min) : d / (max + min);

                if (max == r)
                {
                    h = (g - b) / d + (g < b ? 6 : 0);
                }
                else if (max == g)
                {
                    h = (b - r) / d + 2;
                }
                else // max == b
                {
                    h = (r - g) / d + 4;
                }

                h /= 6.0;
            }
        }

        private static Color HslToRgb(double h, double s, double l)
        {
            double r, g, b;

            if (Math.Abs(s) < 0.0001)
            {
                r = g = b = l; // achromatic
            }
            else
            {
                Func<double, double, double, double> hue2rgb = (p, q, t) =>
                {
                    if (t < 0) t += 1;
                    if (t > 1) t -= 1;
                    if (t < 1.0 / 6) return p + (q - p) * 6 * t;
                    if (t < 1.0 / 2) return q;
                    if (t < 2.0 / 3) return p + (q - p) * (2.0 / 3 - t) * 6;
                    return p;
                };

                double q = l < 0.5 ? l * (1 + s) : l + s - l * s;
                double p = 2 * l - q;
                r = hue2rgb(p, q, h + 1.0 / 3);
                g = hue2rgb(p, q, h);
                b = hue2rgb(p, q, h - 1.0 / 3);
            }

            return Color.FromArgb(
                (int)Math.Round(r * 255),
                (int)Math.Round(g * 255),
                (int)Math.Round(b * 255));
        }
    }
}