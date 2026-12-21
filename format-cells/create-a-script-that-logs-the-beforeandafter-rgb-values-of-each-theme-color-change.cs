// Title: C# example to log original and updated RGB values for every Aspose.Cells theme color and save the workbook
// Common Searches: C# Aspose.Cells iterate ThemeColorType and print before after RGB values | how to retrieve and modify theme colors in an Excel workbook using Aspose.Cells | log theme color changes to console with Aspose.Cells GetThemeColor SetThemeColor | save workbook after changing theme colors programmatically with Aspose.Cells .NET | sample code for random RGB offset on Excel theme colors using Aspose.Cells
// Tags: Aspose.Cells GetThemeColor SetThemeColor C# | theme color RGB logging Aspose.Cells | iterate ThemeColorType enumeration .NET | modify Excel theme colors programmatically | save workbook as XLSX after theme update

using System;
using System.Drawing;
using System.Collections.Generic;
using Aspose.Cells;

namespace ThemeColorLogger
{
    // The sample creates a workbook, loops through all ThemeColorType values, reads each original theme color, applies a random RGB offset, sets the new color back, logs the before‑and‑after RGB components to the console, and finally saves the workbook as an XLSX file with the updated theme colors.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook (or load an existing one if you prefer)
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook(); // creates a blank workbook

                // -----------------------------------------------------------------
                // 2. Prepare a list of all ThemeColorType values to iterate through
                // -----------------------------------------------------------------
                ThemeColorType[] themeTypes = (ThemeColorType[])Enum.GetValues(typeof(ThemeColorType));

                // -----------------------------------------------------------------
                // 3. Log header
                // -----------------------------------------------------------------
                Console.WriteLine("=== Theme Color Change Log ===");
                Console.WriteLine($"Generated on: {DateTime.Now}");
                Console.WriteLine();

                // -----------------------------------------------------------------
                // 4. For each theme color, capture the original RGB, change it,
                //    then capture the new RGB and output both.
                // -----------------------------------------------------------------
                Random rnd = new Random();

                foreach (ThemeColorType type in themeTypes)
                {
                    // Get the original theme color (as System.Drawing.Color)
                    Color originalColor = workbook.GetThemeColor(type);

                    // Generate a new color – for demo we slightly modify the original
                    // by adding a random offset to each channel (clamped to 0‑255).
                    int offsetR = rnd.Next(-30, 31);
                    int offsetG = rnd.Next(-30, 31);
                    int offsetB = rnd.Next(-30, 31);

                    int newR = Math.Max(0, Math.Min(255, originalColor.R + offsetR));
                    int newG = Math.Max(0, Math.Min(255, originalColor.G + offsetG));
                    int newB = Math.Max(0, Math.Min(255, originalColor.B + offsetB));

                    Color newColor = Color.FromArgb(newR, newG, newB);

                    // Apply the new color to the workbook theme
                    workbook.SetThemeColor(type, newColor);

                    // Retrieve the color again to confirm the change
                    Color afterColor = workbook.GetThemeColor(type);

                    // Log the before‑and‑after values
                    Console.WriteLine($"ThemeColorType: {type}");
                    Console.WriteLine($"  Before -> R:{originalColor.R} G:{originalColor.G} B:{originalColor.B}");
                    Console.WriteLine($"  After  -> R:{afterColor.R} G:{afterColor.G} B:{afterColor.B}");
                    Console.WriteLine();
                }

                // -----------------------------------------------------------------
                // 5. Save the workbook so the theme changes are persisted
                // -----------------------------------------------------------------
                string outPath = "ThemeColorChanged.xlsx";
                workbook.Save(outPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outPath}\" with updated theme colors.");
            }
            catch (Exception ex)
            {
                // Ensure any failure is reported – no hidden placeholders
                Console.WriteLine("An error occurred while processing theme colors:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
