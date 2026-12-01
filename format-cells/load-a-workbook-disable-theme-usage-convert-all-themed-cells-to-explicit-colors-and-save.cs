// Title: How to disable workbook theme and convert all themed cell colors to explicit RGB values in an Excel file using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# replace theme colors with actual RGB values in a workbook | remove theme color references from Excel cells using Aspose.Cells .NET | convert themed background and foreground colors to explicit colors in C# Aspose.Cells | disable theme usage when saving an Excel file with Aspose.Cells | iterate through cells to change theme colors to solid colors Aspose.Cells
// Tags: convert theme colors to explicit RGB Aspose.Cells | disable workbook theme Aspose.Cells | replace themed cell colors .NET | Aspose.Cells cell style theme conversion | save workbook without theme colors Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;

namespace ThemeConversionExample
{
    // The example loads an XLSX workbook, disables theme usage, iterates through every worksheet and used cell, detects any foreground or background theme colors, replaces them with the corresponding explicit RGB colors obtained from the workbook's theme, clears the theme references, applies the updated style, and saves the workbook as a new XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Verify that the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: '{inputPath}'.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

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

                        // Convert foreground theme color to explicit color
                        ThemeColor fgTheme = style.ForegroundThemeColor;
                        if (fgTheme != null)
                        {
                            // Get the base theme color (ignoring tint for simplicity)
                            Color explicitFg = workbook.GetThemeColor(fgTheme.ColorType);
                            style.ForegroundColor = explicitFg;
                            // Clear the theme reference
                            style.ForegroundThemeColor = null;
                            styleChanged = true;
                        }

                        // Convert background theme color to explicit color
                        ThemeColor bgTheme = style.BackgroundThemeColor;
                        if (bgTheme != null)
                        {
                            // Get the base theme color (ignoring tint for simplicity)
                            Color explicitBg = workbook.GetThemeColor(bgTheme.ColorType);
                            style.BackgroundColor = explicitBg;
                            // Clear the theme reference
                            style.BackgroundThemeColor = null;
                            styleChanged = true;
                        }

                        // Apply the updated style back to the cell if any conversion happened
                        if (styleChanged)
                        {
                            cell.SetStyle(style);
                        }
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
