// Title: Export an Excel workbook’s theme and standard color palette to a new worksheet using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells export workbook theme colors to a separate sheet | list Excel standard 56‑color palette with Aspose.Cells .NET | save theme palette and custom colors to a worksheet using Aspose.Cells | retrieve ThemeColorType values with RGB and hex codes in C# Aspose.Cells | add a ThemePalette worksheet to an existing Excel file with Aspose.Cells
// Tags: Aspose.Cells write theme colors to new worksheet | extract standard 56‑color palette from Workbook.Colors | enumerate ThemeColorType and get RGB hex with Aspose.Cells | auto‑fit columns for exported palette data Aspose.Cells | save workbook with added ThemePalette sheet Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;

namespace ThemePaletteExport
{
    // The example loads an existing workbook (or creates a blank one), adds a worksheet named "ThemePalette", writes the 56‑color standard palette and all ThemeColorType entries with their RGB and hexadecimal values, auto‑fits the columns for readability, and saves the file as "Workbook_With_ThemePalette.xlsx" using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine source workbook path (optional argument)
            string sourcePath = args.Length > 0 ? args[0] : "SourceWorkbook.xlsx";
            string outputPath = "Workbook_With_ThemePalette.xlsx";

            Workbook workbook = null;

            try
            {
                if (File.Exists(sourcePath))
                {
                    Console.WriteLine($"Loading workbook from \"{sourcePath}\"...");
                    workbook = new Workbook(sourcePath);
                }
                else
                {
                    Console.WriteLine($"Source file \"{sourcePath}\" not found. Creating a new blank workbook.");
                    workbook = new Workbook();
                }

                // Add a new worksheet to hold the palette information
                int sheetIndex = workbook.Worksheets.Add();
                Worksheet paletteSheet = workbook.Worksheets[sheetIndex];
                paletteSheet.Name = "ThemePalette";

                Cells cells = paletteSheet.Cells;

                int currentRow = 0;

                // Write header for the standard 56‑color palette
                cells[currentRow, 0].PutValue("Standard Palette (Index 0‑55)");
                currentRow++;

                cells[currentRow, 0].PutValue("Index");
                cells[currentRow, 1].PutValue("Red");
                cells[currentRow, 2].PutValue("Green");
                cells[currentRow, 3].PutValue("Blue");
                cells[currentRow, 4].PutValue("Hex");
                currentRow++;

                // Export the 56‑color palette (Workbook.Colors)
                // Workbook.Colors returns a Color[] of length 56
                Color[] paletteColors = workbook.Colors;
                if (paletteColors == null || paletteColors.Length == 0)
                {
                    Console.WriteLine("Warning: The workbook does not contain a standard palette. Skipping palette export.");
                }
                else
                {
                    for (int i = 0; i < paletteColors.Length; i++)
                    {
                        Color c = paletteColors[i];
                        cells[currentRow, 0].PutValue(i);
                        cells[currentRow, 1].PutValue(c.R);
                        cells[currentRow, 2].PutValue(c.G);
                        cells[currentRow, 3].PutValue(c.B);
                        cells[currentRow, 4].PutValue($"#{c.R:X2}{c.G:X2}{c.B:X2}");
                        currentRow++;
                    }
                }

                // Add a blank row before theme colors
                currentRow++;

                // Write header for theme colors
                cells[currentRow, 0].PutValue("Theme Colors");
                currentRow++;

                cells[currentRow, 0].PutValue("ThemeColorType");
                cells[currentRow, 1].PutValue("Red");
                cells[currentRow, 2].PutValue("Green");
                cells[currentRow, 3].PutValue("Blue");
                cells[currentRow, 4].PutValue("Hex");
                currentRow++;

                // Export all ThemeColorType values using Workbook.GetThemeColor
                foreach (ThemeColorType type in Enum.GetValues(typeof(ThemeColorType)))
                {
                    // Some ThemeColorType values are not used in older Excel versions; GetThemeColor still returns a Color.
                    Color themeColor = workbook.GetThemeColor(type);
                    cells[currentRow, 0].PutValue(type.ToString());
                    cells[currentRow, 1].PutValue(themeColor.R);
                    cells[currentRow, 2].PutValue(themeColor.G);
                    cells[currentRow, 3].PutValue(themeColor.B);
                    cells[currentRow, 4].PutValue($"#{themeColor.R:X2}{themeColor.G:X2}{themeColor.B:X2}");
                    currentRow++;
                }

                // Auto‑fit columns for better readability
                for (int col = 0; col <= 4; col++)
                {
                    paletteSheet.AutoFitColumn(col);
                }

                // Save the workbook with the exported palette sheet
                Console.WriteLine($"Saving workbook with theme palette to \"{outputPath}\"...");
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine("Export completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while exporting the theme palette:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
