// Title: Scan an Excel workbook with Aspose.Cells for .NET to find and log cells that use ThemeColor or ThemeColorIndex
// Common Searches: C# Aspose.Cells how to list cells that use theme colors in an Excel file | detect cells with ThemeColorIndex in a workbook using Aspose.Cells for .NET | log addresses of cells that have theme‑based font or fill colors with Aspose.Cells | enumerate cells using foreground or background theme color in an .xlsx via Aspose.Cells C# | find cells with theme‑based style properties in Aspose.Cells .NET
// Tags: scan workbook for theme color usage Aspose.Cells | log cells using ThemeColorIndex enumeration C# | detect theme‑based font color Aspose.Cells | identify cells with foreground theme color Aspose.Cells | enumerate cells with background theme color .NET

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ThemeColorCellScanner
{
    // The example loads an Excel workbook, iterates through every worksheet and cell up to the maximum used row and column, checks each cell's style for any theme‑based colors (Font.ThemeColor, Font.ThemeColorIndex via reflection, ForegroundThemeColor, BackgroundThemeColor), records the A1 addresses of matching cells, and writes the list along with workbook details to a log file.
    class Program
    {
        /// <param name="args">
        /// Optional command‑line arguments.
        /// args[0] – path to the input Excel file (default: "input.xlsx").
        /// args[1] – path to the output log file (default: "ThemeColorCellsLog.txt").
        /// </param>
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Resolve input / output paths
            // -----------------------------------------------------------------
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string logPath   = args.Length > 1 ? args[1] : "ThemeColorCellsLog.txt";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            // -----------------------------------------------------------------
            // 2. Load the workbook
            // -----------------------------------------------------------------
            Workbook workbook = null;
            try
            {
                workbook = new Workbook(inputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 3. Prepare a list to collect cell addresses that use theme colors
            // -----------------------------------------------------------------
            List<string> cellsUsingTheme = new List<string>();

            // -----------------------------------------------------------------
            // 4. Iterate through all worksheets and cells
            // -----------------------------------------------------------------
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Determine the used range – we also examine cells outside the used range
                // because a style can be applied to empty cells.
                int maxRow = Math.Max(sheet.Cells.MaxDataRow, sheet.Cells.MaxRow);
                int maxCol = Math.Max(sheet.Cells.MaxDataColumn, sheet.Cells.MaxColumn);

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = sheet.Cells[row, col];
                        if (cell == null) continue; // safety check

                        // Retrieve the style of the cell
                        Style style = cell.GetStyle();

                        // -----------------------------------------------------------------
                        // 5. Detect usage of theme‑based colors.
                        //    Theme colors can appear in several places:
                        //      • Font.ThemeColor (or Font.ThemeColorIndex in older APIs)
                        //      • ForegroundThemeColor
                        //      • BackgroundThemeColor
                        // -----------------------------------------------------------------
                        bool usesTheme = false;

                        // Font theme color (newer API uses ThemeColor class)
                        if (style.Font != null && style.Font.ThemeColor != null)
                            usesTheme = true;

                        // Some older versions expose Font.ThemeColorIndex – check via reflection
                        // to stay compatible with both API shapes.
                        if (!usesTheme && style.Font != null)
                        {
                            var fontType = style.Font.GetType();
                            var indexProp = fontType.GetProperty("ThemeColorIndex");
                            if (indexProp != null)
                            {
                                var indexValue = indexProp.GetValue(style.Font);
                                // The enum underlying type is int; a value of 0 usually means "None".
                                if (indexValue != null && Convert.ToInt32(indexValue) != 0)
                                    usesTheme = true;
                            }
                        }

                        // Cell foreground / background theme colors
                        if (!usesTheme && style.ForegroundThemeColor != null)
                            usesTheme = true;
                        if (!usesTheme && style.BackgroundThemeColor != null)
                            usesTheme = true;

                        if (usesTheme)
                        {
                            // Record the address in A1 notation together with the sheet name
                            string address = $"{sheet.Name}!{cell.Name}";
                            cellsUsingTheme.Add(address);
                        }
                    }
                }
            }

            // -----------------------------------------------------------------
            // 6. Write results to console and to the log file
            // -----------------------------------------------------------------
            try
            {
                using (StreamWriter writer = new StreamWriter(logPath, false))
                {
                    writer.WriteLine($"Theme‑color usage scan for workbook: {Path.GetFullPath(inputPath)}");
                    writer.WriteLine($"Date/Time: {DateTime.Now}");
                    writer.WriteLine($"Total cells using theme colors: {cellsUsingTheme.Count}");
                    writer.WriteLine();

                    foreach (string addr in cellsUsingTheme)
                    {
                        writer.WriteLine(addr);
                    }
                }

                Console.WriteLine($"Scan complete. {cellsUsingTheme.Count} cell(s) use theme colors.");
                Console.WriteLine($"Log written to: {Path.GetFullPath(logPath)}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to write log file: {ex.Message}");
            }

            // -----------------------------------------------------------------
            // 7. Clean up
            // -----------------------------------------------------------------
            workbook?.Dispose();
        }
    }
}
