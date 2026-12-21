// Title: Create a CSV report of worksheet, row, column and address for cells where Style.QuotePrefix is true using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells how to export cells that have QuotePrefix set to a CSV file | list all cells with QuotePrefix flag in an Excel workbook using Aspose.Cells .NET | Aspose.Cells iterate used range and find QuotePrefix style in C# | generate report of quote‑prefix cells with row and column indices using Aspose.Cells | extract cells with leading apostrophe (QuotePrefix) from .xlsx via Aspose.Cells C#
// Tags: Aspose.Cells QuotePrefix style detection | C# CSV export of quoted‑prefix cells | used range iteration Aspose.Cells | cell address and indices reporting Aspose.Cells | Excel quote‑prefix flag extraction .NET

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace QuotePrefixReport
{
    // The C# program loads an .xlsx workbook with Aspose.Cells, iterates each worksheet's used range, checks each cell's Style.QuotePrefix flag, and records the worksheet name, zero‑based row and column indices, and cell address. The collected information is written to a CSV file or displayed on the console.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length < 1)
            {
                Console.WriteLine("Usage: QuotePrefixReport <input.xlsx> [output.csv]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length >= 2 ? args[1] : null;

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                List<string> reportLines = new List<string>();
                // Header for CSV/report
                reportLines.Add("Worksheet,RowIndex,ColumnIndex,CellAddress");

                // Iterate through each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;
                    // Determine the used range to avoid scanning the entire sheet
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    // If the sheet is completely empty, MaxDataRow/Column are -1
                    if (maxRow < 0 || maxCol < 0)
                        continue;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];
                            // Skip null cells (no data)
                            if (cell == null || cell.Type == CellValueType.IsNull)
                                continue;

                            // Retrieve the style of the cell
                            Style style = cell.GetStyle();

                            // Check the QuotePrefix flag
                            if (style.QuotePrefix)
                            {
                                // Build a line with worksheet name, zero‑based row, zero‑based column and address (e.g., B10)
                                string line = $"{sheet.Name},{row},{col},{cell.Name}";
                                reportLines.Add(line);
                            }
                        }
                    }
                }

                // Output the report
                if (outputPath != null)
                {
                    // Write to CSV file
                    File.WriteAllLines(outputPath, reportLines);
                    Console.WriteLine($"Report written to \"{outputPath}\" with {reportLines.Count - 1} entries.");
                }
                else
                {
                    // Write to console
                    Console.WriteLine("QuotePrefix cells report:");
                    foreach (string line in reportLines)
                    {
                        Console.WriteLine(line);
                    }
                }
            }
            catch (Exception ex)
            {
                // Report any unexpected errors
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
