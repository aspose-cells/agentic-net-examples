// Title: C# program to identify and log Excel cells that use ThemeColor values with Aspose.Cells
// Common Searches: how to list cells that have ThemeColor applied using Aspose.Cells in C# | Aspose.Cells C# find cells with Font.ThemeColor property | log addresses of cells using background ThemeColor in a .xlsx workbook | scan workbook for ThemeColorIndex enumeration in Aspose.Cells .NET | retrieve A1 addresses of cells with theme colors via Aspose.Cells API
// Tags: Aspose.Cells ThemeColor detection C# | log cells with theme colors Aspose | enumerate cells using Font.ThemeColor Aspose.Cells | Excel ThemeColorIndex inspection .NET | retrieve cell addresses with theme color Aspose.Cells | scan workbook for theme color usage C#

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace ThemeColorInspector
{
    // The example loads an Excel workbook with Aspose.Cells, iterates through every worksheet and each styled cell, checks Font.ThemeColor, ForegroundThemeColor, and BackgroundThemeColor for ThemeColor values, records the A1‑style addresses of matching cells, and writes the list to a log file for review.
    class Program
    {
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            Console.WriteLine("=== Aspose.Cells ThemeColor Usage Inspector ===");

            // -----------------------------------------------------------------
            // 1. Validate input arguments
            // -----------------------------------------------------------------
            if (args == null || args.Length == 0)
            {
                Console.WriteLine("Error: No workbook file path supplied.");
                Console.WriteLine("Usage: ThemeColorInspector.exe <full_path_to_excel_file>");
                return;
            }

            string workbookPath = args[0];

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: The file \"{workbookPath}\" does not exist.");
                return;
            }

            // -----------------------------------------------------------------
            // 2. Load the workbook
            // -----------------------------------------------------------------
            Workbook workbook;
            try
            {
                workbook = new Workbook(workbookPath);
                Console.WriteLine($"Successfully loaded workbook: {Path.GetFileName(workbookPath)}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading workbook: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 3. Scan all worksheets and cells for ThemeColor usage
            // -----------------------------------------------------------------
            List<string> cellsUsingThemeColor = new List<string>();

            for (int wsIndex = 0; wsIndex < workbook.Worksheets.Count; wsIndex++)
            {
                Worksheet sheet = workbook.Worksheets[wsIndex];
                Console.WriteLine($"Scanning worksheet \"{sheet.Name}\"...");

                // The Cells collection enumerates every cell that has data or a style applied.
                foreach (Cell cell in sheet.Cells)
                {
                    // Retrieve the style once – it is cheap because Aspose caches it.
                    Style style = cell.GetStyle();

                    bool usesThemeColor = false;

                    // Font theme color
                    if (style.Font != null && style.Font.ThemeColor != null)
                    {
                        usesThemeColor = true;
                    }

                    // Foreground (font) theme color (alternative property)
                    if (style.ForegroundThemeColor != null)
                    {
                        usesThemeColor = true;
                    }

                    // Background theme color
                    if (style.BackgroundThemeColor != null)
                    {
                        usesThemeColor = true;
                    }

                    // If any of the above is true, record the cell address.
                    if (usesThemeColor)
                    {
                        // Cell.Name returns the A1‑style address (e.g., "B5").
                        string address = $"{sheet.Name}!{cell.Name}";
                        cellsUsingThemeColor.Add(address);
                    }
                }
            }

            // -----------------------------------------------------------------
            // 4. Report results
            // -----------------------------------------------------------------
            Console.WriteLine();
            Console.WriteLine("=== ThemeColor Usage Report ===");
            if (cellsUsingThemeColor.Count == 0)
            {
                Console.WriteLine("No cells were found that use ThemeColor (ThemeColorType) values.");
            }
            else
            {
                Console.WriteLine($"Found {cellsUsingThemeColor.Count} cell(s) using ThemeColor:");
                foreach (string addr in cellsUsingThemeColor)
                {
                    Console.WriteLine($" - {addr}");
                }

                // Write to a log file in the same folder as the input workbook.
                string logFilePath = Path.Combine(Path.GetDirectoryName(workbookPath) ?? Environment.CurrentDirectory,
                                                  "ThemeColorUsageLog.txt");
                try
                {
                    File.WriteAllLines(logFilePath, cellsUsingThemeColor);
                    Console.WriteLine();
                    Console.WriteLine($"Log file written to: {logFilePath}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error writing log file: {ex.Message}");
                }
            }

            Console.WriteLine();
            Console.WriteLine("Inspection completed.");
        }
    }
}
