// Title: How to replace an Excel workbook’s theme font with a custom font and refresh all cell styles using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# change workbook theme font and apply to existing cells | set custom default font for all cells in an existing .xlsx using Aspose.Cells | replace Excel theme font programmatically with Aspose.Cells .NET | update cell styles after changing default workbook style font Aspose.Cells | apply custom font to every used cell in a workbook with Aspose.Cells C#
// Tags: replace workbook theme font Aspose.Cells | set default style font .NET | apply custom font to all cells Aspose.Cells | iterate worksheets update cell style C# | save workbook with custom font Xlsx Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace ReplaceThemeFontDemo
{
    // The example loads an input .xlsx file, sets the workbook's DefaultStyle font to a user‑specified custom font, iterates through each worksheet and every used cell to apply the same font while preserving other style attributes, and finally saves the modified workbook to the desired output path.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length != 3)
            {
                Console.WriteLine("Incorrect number of arguments.");
                Console.WriteLine("Usage: ReplaceThemeFontDemo.exe <input.xlsx> <output.xlsx> <CustomFontName>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];
            string customFont = args[2];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // -----------------------------------------------------------------
                // 1. Set the default style font to the custom font
                // -----------------------------------------------------------------
                // This affects newly created cells and the default style of the workbook.
                Style defaultStyle = workbook.DefaultStyle;
                defaultStyle.Font.Name = customFont;
                workbook.DefaultStyle = defaultStyle;
                Console.WriteLine($"Default workbook style font set to \"{customFont}\".");

                // -----------------------------------------------------------------
                // 2. Iterate through all worksheets and update each cell's style
                // -----------------------------------------------------------------
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;

                    // Determine the used range to avoid iterating over the entire sheet
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    // If the sheet is completely empty, MaxDataRow/Column return -1
                    if (maxRow < 0 || maxCol < 0)
                        continue;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];
                            Style style = cell.GetStyle();

                            // Apply the custom font to the cell style
                            style.Font.Name = customFont;

                            // Preserve other style attributes (bold, italic, color, etc.)
                            cell.SetStyle(style);
                        }
                    }
                }

                // -----------------------------------------------------------------
                // 3. Save the modified workbook
                // -----------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
