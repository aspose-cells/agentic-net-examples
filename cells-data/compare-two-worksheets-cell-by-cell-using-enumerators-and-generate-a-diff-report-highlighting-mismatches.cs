using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace WorksheetDiffReport
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input file paths – adjust as needed or pass via command‑line arguments
            string filePath1 = args.Length > 0 ? args[0] : "Sheet1.xlsx";
            string filePath2 = args.Length > 1 ? args[1] : "Sheet2.xlsx";

            if (!File.Exists(filePath1))
            {
                Console.WriteLine($"Error: File not found – {filePath1}");
                return;
            }
            if (!File.Exists(filePath2))
            {
                Console.WriteLine($"Error: File not found – {filePath2}");
                return;
            }

            try
            {
                // Load workbooks
                Workbook wb1 = new Workbook(filePath1);
                Workbook wb2 = new Workbook(filePath2);

                // For simplicity we compare the first worksheet of each workbook
                Worksheet ws1 = wb1.Worksheets[0];
                Worksheet ws2 = wb2.Worksheets[0];

                // Determine the used range for each worksheet
                int maxRow1 = ws1.Cells.MaxDataRow;
                int maxCol1 = ws1.Cells.MaxDataColumn;
                int maxRow2 = ws2.Cells.MaxDataRow;
                int maxCol2 = ws2.Cells.MaxDataColumn;

                // Use the larger extents so that extra cells are also reported
                int maxRow = Math.Max(maxRow1, maxRow2);
                int maxCol = Math.Max(maxCol1, maxCol2);

                // Create ranges that cover the whole used area
                Aspose.Cells.Range range1 = ws1.Cells.CreateRange(0, 0, maxRow + 1, maxCol + 1);
                Aspose.Cells.Range range2 = ws2.Cells.CreateRange(0, 0, maxRow + 1, maxCol + 1);

                // Obtain enumerators for both ranges
                IEnumerator enum1 = range1.GetEnumerator();
                IEnumerator enum2 = range2.GetEnumerator();

                List<string> mismatches = new List<string>();
                int cellIndex = 0;

                // Iterate through both enumerators simultaneously
                while (enum1.MoveNext() && enum2.MoveNext())
                {
                    Cell cell1 = enum1.Current as Cell;
                    Cell cell2 = enum2.Current as Cell;

                    // Defensive check – should never be null, but guard anyway
                    if (cell1 == null || cell2 == null)
                    {
                        mismatches.Add($"[Index {cellIndex}] Unexpected null cell encountered.");
                        cellIndex++;
                        continue;
                    }

                    // Compare values (use string representation for a generic comparison)
                    string val1 = cell1.Value?.ToString() ?? string.Empty;
                    string val2 = cell2.Value?.ToString() ?? string.Empty;

                    if (!val1.Equals(val2))
                    {
                        mismatches.Add(
                            $"Mismatch at {cell1.Name}: \"{val1}\" vs {cell2.Name}: \"{val2}\"");
                    }

                    cellIndex++;
                }

                // If one enumerator has remaining cells, report them as extra
                while (enum1.MoveNext())
                {
                    Cell cell1 = enum1.Current as Cell;
                    string val1 = cell1?.Value?.ToString() ?? string.Empty;
                    mismatches.Add(
                        $"Extra cell in first worksheet at {cell1?.Name}: \"{val1}\" (no counterpart)");
                }

                while (enum2.MoveNext())
                {
                    Cell cell2 = enum2.Current as Cell;
                    string val2 = cell2?.Value?.ToString() ?? string.Empty;
                    mismatches.Add(
                        $"Extra cell in second worksheet at {cell2?.Name}: \"{val2}\" (no counterpart)");
                }

                // Output the diff report
                Console.WriteLine("=== Worksheet Diff Report ===");
                if (mismatches.Count == 0)
                {
                    Console.WriteLine("No differences found – worksheets are identical within the compared range.");
                }
                else
                {
                    foreach (string line in mismatches)
                    {
                        Console.WriteLine(line);
                    }
                }

                // Save the report to a text file
                string reportPath = "WorksheetDiffReport.txt";
                try
                {
                    File.WriteAllLines(reportPath, mismatches);
                    Console.WriteLine($"\nDiff report saved to: {Path.GetFullPath(reportPath)}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to write report file: {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred during processing: {ex.Message}");
            }
        }
    }
}