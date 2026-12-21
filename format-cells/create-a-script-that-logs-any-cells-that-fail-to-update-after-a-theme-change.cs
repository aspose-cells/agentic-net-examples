// Title: C# script to log Excel cells that do not update their style after applying a theme with Aspose.Cells
// Common Searches: how to log cells that keep the same style after using Aspose.Cells ChangeTheme in C# | detect unchanged cell formatting after applying a theme with Aspose.Cells .NET | compare cell style before and after theme change using Aspose.Cells workbook | Aspose.Cells C# capture cell style snapshot and write failures to a log file | validate theme application on an Excel workbook and list cells that failed to update
// Tags: Aspose.Cells theme change validation | log cells with unchanged style .NET | capture cell style snapshot Aspose.Cells | compare original and updated cell styles C# | detect failed style updates after ChangeTheme

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace ThemeChangeCellValidator
{
    // The example loads an Excel workbook with Aspose.Cells, records the style of every used cell, attempts to apply a specified theme via reflection, recalculates formulas, captures the styles again, and then compares font color, background color, and font name. Cells whose styles did not change—or that disappear—are written to a log file and reported on the console, with directory handling and error reporting.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: ThemeChangeCellValidator <inputFile> <themeName> [logFile]");
                return;
            }

            string inputFile = args[0];
            string themeName = args[1];
            string logFile = args.Length >= 3 ? args[2] : "failed_cells.log";

            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Error: Input file \"{inputFile}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputFile);

                // Enable shared mode for revision tracking (optional)
                workbook.Settings.Shared = true;

                // Capture original styles of all used cells
                var originalCellStyles = CaptureCellStyles(workbook);

                // Attempt to change the theme using reflection (method may not exist in older versions)
                var changeThemeMethod = typeof(Workbook).GetMethod("ChangeTheme", new[] { typeof(string) });
                if (changeThemeMethod != null)
                {
                    changeThemeMethod.Invoke(workbook, new object[] { themeName });
                }
                else
                {
                    Console.WriteLine("ChangeTheme method is not available in this Aspose.Cells version. Skipping theme change.");
                }

                // Recalculate formulas (themes may affect number formats)
                workbook.CalculateFormula();

                // Capture styles after the (attempted) theme change
                var updatedCellStyles = CaptureCellStyles(workbook);

                // Determine cells that did not reflect any style change
                List<string> failedCells = new List<string>();

                foreach (var kvp in originalCellStyles)
                {
                    string address = kvp.Key;
                    Style originalStyle = kvp.Value;

                    if (!updatedCellStyles.TryGetValue(address, out Style updatedStyle))
                    {
                        // Cell disappeared after theme change – treat as failure.
                        failedCells.Add($"{address} (cell missing after theme change)");
                        continue;
                    }

                    bool fontColorChanged = !originalStyle.Font.Color.Equals(updatedStyle.Font.Color);
                    bool bgColorChanged = !originalStyle.ForegroundColor.Equals(updatedStyle.ForegroundColor);
                    bool fontNameChanged = !originalStyle.Font.Name.Equals(updatedStyle.Font.Name, StringComparison.OrdinalIgnoreCase);

                    if (!fontColorChanged && !bgColorChanged && !fontNameChanged)
                    {
                        failedCells.Add(address);
                    }
                }

                // Ensure the directory for the log file exists
                try
                {
                    string logDir = Path.GetDirectoryName(Path.GetFullPath(logFile));
                    if (!string.IsNullOrEmpty(logDir) && !Directory.Exists(logDir))
                    {
                        Directory.CreateDirectory(logDir);
                    }
                }
                catch (Exception dirEx)
                {
                    Console.WriteLine($"Warning: Could not create log directory. {dirEx.Message}");
                }

                // Write results to console and log file
                using (StreamWriter sw = new StreamWriter(logFile, false))
                {
                    if (failedCells.Count == 0)
                    {
                        string msg = "All monitored cells were updated successfully after applying the theme.";
                        Console.WriteLine(msg);
                        sw.WriteLine(msg);
                    }
                    else
                    {
                        string header = $"Cells that failed to update after applying theme \"{themeName}\":";
                        Console.WriteLine(header);
                        sw.WriteLine(header);
                        foreach (string cellAddr in failedCells)
                        {
                            Console.WriteLine(cellAddr);
                            sw.WriteLine(cellAddr);
                        }
                    }
                }

                Console.WriteLine($"Log written to: {Path.GetFullPath(logFile)}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static Dictionary<string, Style> CaptureCellStyles(Workbook workbook)
        {
            var dict = new Dictionary<string, Style>(StringComparer.OrdinalIgnoreCase);

            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Get the used range; fully qualify to avoid ambiguity with System.Range
                Aspose.Cells.Range usedRange = sheet.Cells.MaxDisplayRange;

                if (usedRange == null)
                {
                    continue; // No used cells on this sheet
                }

                int startRow = usedRange.FirstRow;
                int endRow = usedRange.FirstRow + usedRange.RowCount - 1;
                int startCol = usedRange.FirstColumn;
                int endCol = usedRange.FirstColumn + usedRange.ColumnCount - 1;

                for (int row = startRow; row <= endRow; row++)
                {
                    for (int col = startCol; col <= endCol; col++)
                    {
                        Cell cell = sheet.Cells[row, col];
                        string address = $"{sheet.Name}!{cell.Name}";
                        // GetStyle returns a copy of the style, sufficient for our snapshot
                        Style styleCopy = cell.GetStyle();
                        dict[address] = styleCopy;
                    }
                }
            }

            return dict;
        }
    }
}
