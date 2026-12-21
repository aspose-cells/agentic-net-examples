// Title: Extract Excel workbook theme accent colors and convert them to HSL using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# get theme accent colors from an existing workbook | convert Excel theme RGB colors to HSL in C# | list all six accent colors of a workbook theme with Aspose.Cells | C# console program to display theme accent colors as HSL values | retrieve default theme colors when no workbook file is supplied using Aspose.Cells
// Tags: Aspose.Cells GetThemeColor usage | extract workbook theme accent colors C# | color space conversion HSL C# | handling missing workbook file Aspose.Cells | console output of theme colors C#

using System;
using System.Drawing;
using Aspose.Cells;

namespace ThemeAccentColorExtractor
{
    // The sample loads a workbook from a file path or creates a new workbook with the default theme, iterates through the six ThemeColorType accent colors, retrieves each RGB value via Workbook.GetThemeColor, converts the RGB values to HSL using a custom RgbToHsl method, and writes both the RGB and HSL components to the console.
    class Program
    {
        /// <param name="color">The source System.Drawing.Color.</param>
        /// <param name="h">Hue component (0‑360).</param>
        /// <param name="s">Saturation component (0‑1).</param>
        /// <param name="l">Lightness component (0‑1).</param>
        private static void RgbToHsl(Color color, out double h, out double s, out double l)
        {
            // Normalize RGB values to 0‑1 range
            double r = color.R / 255.0;
            double g = color.G / 255.0;
            double b = color.B / 255.0;

            double max = Math.Max(r, Math.Max(g, b));
            double min = Math.Min(r, Math.Min(g, b));
            double delta = max - min;

            // Lightness
            l = (max + min) / 2.0;

            // Saturation
            if (Math.Abs(delta) < 0.000001)
            {
                // Achromatic case (gray)
                s = 0;
                h = 0; // Hue is undefined, set to 0
                return;
            }

            s = l < 0.5 ? delta / (max + min) : delta / (2.0 - max - min);

            // Hue
            if (Math.Abs(max - r) < 0.000001)
            {
                h = (g - b) / delta;
            }
            else if (Math.Abs(max - g) < 0.000001)
            {
                h = 2.0 + (b - r) / delta;
            }
            else // max == b
            {
                h = 4.0 + (r - g) / delta;
            }

            h *= 60.0;
            if (h < 0)
                h += 360.0;
        }

        static void Main(string[] args)
        {
            try
            {
                // Determine workbook source: either a file path passed as first argument or a new empty workbook.
                Workbook workbook;
                if (args.Length > 0 && System.IO.File.Exists(args[0]))
                {
                    Console.WriteLine($"Loading workbook from \"{args[0]}\"...");
                    workbook = new Workbook(args[0]);
                }
                else
                {
                    Console.WriteLine("No valid input file supplied. Creating a new workbook with default theme.");
                    workbook = new Workbook(); // default theme will be used
                }

                // ThemeColorType values for the six accent colors
                ThemeColorType[] accentTypes = new ThemeColorType[]
                {
                    ThemeColorType.Accent1,
                    ThemeColorType.Accent2,
                    ThemeColorType.Accent3,
                    ThemeColorType.Accent4,
                    ThemeColorType.Accent5,
                    ThemeColorType.Accent6
                };

                Console.WriteLine("Extracting theme accent colors and converting to HSL:");
                for (int i = 0; i < accentTypes.Length; i++)
                {
                    ThemeColorType type = accentTypes[i];
                    Color rgbColor = workbook.GetThemeColor(type);

                    // Convert to HSL
                    RgbToHsl(rgbColor, out double h, out double s, out double l);

                    // Log the result
                    Console.WriteLine($"Accent {i + 1} ({type}):");
                    Console.WriteLine($"  RGB = ({rgbColor.R}, {rgbColor.G}, {rgbColor.B})");
                    Console.WriteLine($"  HSL = (Hue: {h:F2}°, Saturation: {s:F2}, Lightness: {l:F2})");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An error occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
