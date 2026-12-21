// Title: Convert Excel theme-based cell colors to solid RGB colors and save workbook using Aspose.Cells for .NET (C#)
// Common Searches: how to replace Excel theme colors with RGB using Aspose.Cells C# | Aspose.Cells convert themed cell background to explicit color | remove theme formatting from cells in a .xlsx file with Aspose.Cells | C# iterate cells and change theme colors to RGB in Aspose.Cells | save workbook after converting theme colors to solid fill Aspose.Cells
// Tags: convert theme colors to RGB Aspose.Cells | replace themed cell formatting .xlsx C# | solid fill pattern Aspose.Cells style | workbook.Save after color conversion Aspose.Cells | cell style theme color removal Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;

// The example loads an Excel workbook, walks through every cell in all worksheets, detects any foreground or background theme colors, replaces them with the corresponding RGB values using Workbook.GetThemeColor, clears the theme references, forces a solid fill pattern, and finally saves the modified workbook to the specified output file.
class Program
{
    static void Main(string[] args)
    {
        // Validate arguments
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program.exe <input.xlsx> <output.xlsx>");
            return;
        }

        string inputPath = args[0];
        string outputPath = args[1];

        // Verify input file exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file '{inputPath}' not found.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // NOTE: The UseTheme property is not available in recent versions.
            // If needed, theme usage can be controlled via other settings,
            // but for this example we proceed without disabling it.

            // Iterate through all worksheets and cells
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;

                // Enumerate all non‑empty cells
                foreach (Cell cell in cells)
                {
                    Style style = cell.GetStyle();
                    bool styleChanged = false;

                    // Convert foreground theme color to explicit RGB color
                    if (style.ForegroundThemeColor != null)
                    {
                        ThemeColor themeColor = style.ForegroundThemeColor;
                        Color baseColor = workbook.GetThemeColor(themeColor.ColorType);
                        style.ForegroundColor = baseColor;
                        style.ForegroundThemeColor = null;
                        styleChanged = true;
                    }

                    // Convert background theme color to explicit RGB color
                    if (style.BackgroundThemeColor != null)
                    {
                        ThemeColor themeColor = style.BackgroundThemeColor;
                        Color baseColor = workbook.GetThemeColor(themeColor.ColorType);
                        style.BackgroundColor = baseColor;
                        style.BackgroundThemeColor = null;
                        styleChanged = true;
                    }

                    // Ensure the pattern is solid so the colors are visible
                    if (styleChanged && style.Pattern != BackgroundType.Solid)
                    {
                        style.Pattern = BackgroundType.Solid;
                    }

                    // Apply the modified style back to the cell
                    if (styleChanged)
                    {
                        cell.SetStyle(style);
                    }
                }
            }

            // Ensure output directory exists
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
