// Title: Find and log Excel cells that have a leading apostrophe (QuotePrefix) and rich‑text using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells detect cells with both quote prefix and rich text | how to identify Excel cells that start with an apostrophe and contain rich formatting in .NET | list addresses of cells having leading apostrophe and rich‑text using Aspose.Cells | Aspose.Cells C# check IsRichString property together with QuotePrefix | log cells with apostrophe prefix and rich text to a file using Aspose.Cells | iterate workbook to find cells with quote prefix and rich string in C#
// Tags: quote prefix detection Aspose.Cells | rich text cell detection .NET | combined apostrophe and rich‑text cell identification | Aspose.Cells cell address logging | reflection IsRichString property usage | Excel workbook iteration Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using Aspose.Cells;

namespace DetectApostropheRichTextCells
{
    // The example loads an Excel workbook with Aspose.Cells, walks through each worksheet's used range, and checks every non‑empty cell for a leading apostrophe via the QuotePrefix style flag and for rich‑text using reflection on the IsRichString property. Cells that satisfy both conditions are collected with their sheet name and address (e.g., "Sheet1!A1"), the total count and addresses are printed, and the list is saved to a log file (RichApostropheCells.txt) in the same folder as the source workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // Input handling
            // -----------------------------------------------------------------
            string inputPath;
            if (args.Length > 0 && File.Exists(args[0]))
            {
                inputPath = args[0];
            }
            else
            {
                Console.Write("Enter the full path to the Excel file: ");
                inputPath = Console.ReadLine()?.Trim('"');
                if (string.IsNullOrWhiteSpace(inputPath) || !File.Exists(inputPath))
                {
                    Console.WriteLine("Invalid file path. Exiting.");
                    return;
                }
            }

            // -----------------------------------------------------------------
            // Load workbook (guard against missing file)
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
            // Detect cells with leading apostrophe (QuotePrefix) AND rich‑text
            // -----------------------------------------------------------------
            List<string> offendingCells = new List<string>();

            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;

                // Determine the used range. If the sheet is empty, skip.
                int maxRow = cells.MaxDataRow;
                int maxCol = cells.MaxDataColumn;
                if (maxRow < 0 || maxCol < 0)
                    continue;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = cells[row, col];

                        // Skip empty cells
                        if (cell == null || cell.Type == CellValueType.IsNull)
                            continue;

                        // 1. Leading apostrophe detection – QuotePrefix flag in the cell style
                        bool hasQuotePrefix = false;
                        try
                        {
                            hasQuotePrefix = cell.GetStyle().QuotePrefix;
                        }
                        catch
                        {
                            // If style cannot be retrieved, assume false
                            hasQuotePrefix = false;
                        }

                        // 2. Rich‑text detection – use reflection to avoid compile‑time dependency
                        bool isRichText = false;
                        try
                        {
                            PropertyInfo prop = typeof(Cell).GetProperty("IsRichString", BindingFlags.Instance | BindingFlags.Public);
                            if (prop != null && prop.PropertyType == typeof(bool))
                            {
                                isRichText = (bool)prop.GetValue(cell);
                            }
                        }
                        catch
                        {
                            // If reflection fails, treat as false
                            isRichText = false;
                        }

                        if (hasQuotePrefix && isRichText)
                        {
                            // Use the cell's address (e.g., "A1") for logging
                            offendingCells.Add($"{sheet.Name}!{cell.Name}");
                        }
                    }
                }
            }

            // -----------------------------------------------------------------
            // Output results
            // -----------------------------------------------------------------
            Console.WriteLine();
            Console.WriteLine($"Total cells with both leading apostrophe and rich‑text: {offendingCells.Count}");
            if (offendingCells.Count > 0)
            {
                Console.WriteLine("Addresses:");
                foreach (string addr in offendingCells)
                {
                    Console.WriteLine(addr);
                }

                // Write to a log file in the same folder as the input workbook
                string logFilePath = Path.Combine(
                    Path.GetDirectoryName(inputPath) ?? Environment.CurrentDirectory,
                    "RichApostropheCells.txt");

                try
                {
                    File.WriteAllLines(logFilePath, offendingCells);
                    Console.WriteLine($"Log written to: {logFilePath}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to write log file: {ex.Message}");
                }
            }
            else
            {
                Console.WriteLine("No cells matched the criteria.");
            }

            // Clean up
            workbook?.Dispose();
        }
    }
}
