// Title: C# example that extracts and compares Excel theme color palettes before and after changing a theme accent with Aspose.Cells
// Common Searches: how to extract Excel theme colors using Aspose.Cells in C# | C# code to list ThemeColorType values for an Excel workbook | modify Accent1 theme color and view palette changes with Aspose.Cells | generate a before‑and‑after theme palette report for multiple .xlsx files in C# | save a modified Excel file with a custom suffix using Aspose.Cells
// Tags: Aspose.Cells retrieve theme palette | Aspose.Cells set theme accent color | C# generate Excel theme palette report | list ThemeColorType values C# | save modified workbook with suffix Aspose.Cells

using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using Aspose.Cells;

namespace ThemePaletteReport
{
    // The C# program scans an Input folder for .xlsx, .xls, and .xlsm files, loads each workbook with Aspose.Cells, extracts the full theme color palette by iterating over ThemeColorType values, prints the palette before and after setting the Accent1 color to bright green, saves the modified workbook alongside the original with a '_modified' suffix, and outputs a console report for each workbook.
    class Program
    {
        // Retrieves the theme color palette of a workbook.
        static List<string> GetThemePalette(Workbook workbook)
        {
            var result = new List<string>();

            // Iterate through all ThemeColorType values.
            foreach (ThemeColorType type in Enum.GetValues(typeof(ThemeColorType)))
            {
                try
                {
                    Color color = workbook.GetThemeColor(type);
                    result.Add($"{type}: {color}");
                }
                catch (Exception ex)
                {
                    // If a particular type is not supported, note it.
                    result.Add($"{type}: Error retrieving color ({ex.Message})");
                }
            }

            return result;
        }

        // Prints a palette to the console with a heading.
        static void PrintPalette(string heading, List<string> palette)
        {
            Console.WriteLine(heading);
            foreach (var line in palette)
            {
                Console.WriteLine("  " + line);
            }
        }

        // Demonstrates changing a theme color in the workbook.
        static void ApplyThemeChanges(Workbook workbook)
        {
            try
            {
                // Example change: set Accent1 to a light green color.
                Color newColor = Color.FromArgb(0, 255, 0); // bright green
                workbook.SetThemeColor(ThemeColorType.Accent1, newColor);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to apply theme changes: {ex.Message}");
            }
        }

        static void Main(string[] args)
        {
            // Determine the folder that contains the workbooks.
            string inputFolder = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Input");
            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Input folder not found: {inputFolder}");
                return;
            }

            // Gather all Excel files (xlsx, xls, xlsm) in the folder.
            string[] files = Directory.GetFiles(inputFolder, "*.*", SearchOption.TopDirectoryOnly);
            var excelFiles = new List<string>();
            foreach (var f in files)
            {
                string ext = Path.GetExtension(f).ToLowerInvariant();
                if (ext == ".xlsx" || ext == ".xls" || ext == ".xlsm")
                    excelFiles.Add(f);
            }

            if (excelFiles.Count == 0)
            {
                Console.WriteLine("No Excel files found in the input folder.");
                return;
            }

            // Process each workbook.
            foreach (string filePath in excelFiles)
            {
                if (!File.Exists(filePath))
                {
                    Console.WriteLine($"File not found (skipping): {filePath}");
                    continue;
                }

                try
                {
                    Console.WriteLine(new string('=', 80));
                    Console.WriteLine($"Processing workbook: {Path.GetFileName(filePath)}");

                    // Load the workbook.
                    Workbook workbook = new Workbook(filePath);

                    // Capture and display the palette before changes.
                    var beforePalette = GetThemePalette(workbook);
                    PrintPalette("Theme palette BEFORE changes:", beforePalette);

                    // Apply modifications to the theme.
                    ApplyThemeChanges(workbook);

                    // Capture and display the palette after changes.
                    var afterPalette = GetThemePalette(workbook);
                    PrintPalette("Theme palette AFTER changes :", afterPalette);

                    // Save the modified workbook next to the original with a suffix.
                    string outputFile = Path.Combine(
                        Path.GetDirectoryName(filePath) ?? string.Empty,
                        Path.GetFileNameWithoutExtension(filePath) + "_modified" + Path.GetExtension(filePath));

                    workbook.Save(outputFile);
                    Console.WriteLine($"Modified workbook saved as: {Path.GetFileName(outputFile)}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing '{filePath}': {ex.Message}");
                }
            }

            Console.WriteLine(new string('=', 80));
            Console.WriteLine("Report generation completed.");
        }
    }
}
