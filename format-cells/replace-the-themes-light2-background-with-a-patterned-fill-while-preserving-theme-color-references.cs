// Title: How to replace Light2 theme background with a diagonal stripe pattern while keeping the original theme color using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# replace Light2 theme background with patterned fill | preserve original theme color when applying diagonal stripe fill in Excel using Aspose.Cells | change theme-based cell background to a pattern programmatically in .NET | detect theme background color and set BackgroundType.DiagonalStripe with Aspose.Cells | iterate through workbook cells to convert theme background to pattern fill C#
// Tags: theme background pattern conversion Aspose.Cells | diagonal stripe BackgroundType usage Aspose.Cells | retain theme color reference cell formatting | programmatic Light2 theme modification .NET | cell style pattern fill API Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example loads an Excel workbook, walks through every worksheet and each used cell, checks for a theme‑based background, switches the cell style to a DiagonalStripe pattern, assigns the original theme color to the foreground, and saves the updated workbook.
class Program
{
    static void Main()
    {
        // Paths to the input and output workbooks
        const string inputPath = "InputWorkbook.xlsx";
        const string outputPath = "OutputWorkbook.xlsx";

        // Verify that the input file exists before attempting to load it
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Input file \"{inputPath}\" not found.");
            return;
        }

        Workbook workbook;
        try
        {
            // Load the workbook from the specified file
            workbook = new Workbook(inputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to load workbook \"{inputPath}\": {ex.Message}");
            return;
        }

        try
        {
            // Iterate through all worksheets in the workbook
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;

                // Iterate through all used cells in the worksheet
                foreach (Cell cell in cells)
                {
                    Style style = cell.GetStyle();

                    // If the cell has a theme background color, replace it with a patterned fill
                    // while preserving the original theme reference.
                    ThemeColor bgTheme = style.BackgroundThemeColor;
                    if (bgTheme != null)
                    {
                        // Use a valid pattern type (e.g., DiagonalStripe)
                        style.Pattern = BackgroundType.DiagonalStripe;

                        // Preserve the original theme color for the foreground
                        style.ForegroundThemeColor = bgTheme;

                        // Apply the modified style back to the cell
                        cell.SetStyle(style);
                    }
                }
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error while processing workbook: {ex.Message}");
            return;
        }

        // Save the modified workbook
        try
        {
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }
}
