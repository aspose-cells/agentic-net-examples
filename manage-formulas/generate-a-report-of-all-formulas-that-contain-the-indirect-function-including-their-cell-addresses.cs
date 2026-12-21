// Title: C# program using Aspose.Cells to list all INDIRECT formulas with sheet name and cell address, optionally exporting to CSV
// Common Searches: Aspose.Cells C# find cells that use the INDIRECT function in an Excel workbook | generate a report of INDIRECT formulas with their addresses using .NET | list worksheet formulas containing INDIRECT and export to CSV with Aspose.Cells | how to iterate the used range and detect INDIRECT formulas in C# | retrieve A1 style cell address of formulas that include INDIRECT via Aspose.Cells
// Tags: detect INDIRECT formulas Aspose.Cells | enumerate cell formulas with addresses C# | write formula report CSV Aspose.Cells | traverse used range worksheets .NET | obtain A1 cell address from formula Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace IndirectFormulaReporter
{
    // The utility loads an Excel workbook with Aspose.Cells, walks through each worksheet's used range, captures cells whose formulas contain the INDIRECT function, records the sheet name, A1‑style address, and full formula, prints the results to the console, and can optionally write them to a CSV file.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length < 1)
            {
                Console.WriteLine("Error: No input workbook path supplied.");
                Console.WriteLine("Usage: IndirectFormulaReporter.exe <inputWorkbookPath> [outputReportPath]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length >= 2 ? args[1] : null;

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // List to hold found formulas
                List<(string SheetName, string CellAddress, string Formula)> indirectFormulas = new List<(string, string, string)>();

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;

                    // Determine the used range to limit iteration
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
                            if (cell == null)
                                continue;

                            // Check if the cell contains a formula
                            if (cell.IsFormula)
                            {
                                string formula = cell.Formula;
                                if (!string.IsNullOrEmpty(formula) &&
                                    formula.IndexOf("INDIRECT", StringComparison.OrdinalIgnoreCase) >= 0)
                                {
                                    // Cell.Name returns the address in A1 style (e.g., "B5")
                                    string address = cell.Name;
                                    indirectFormulas.Add((sheet.Name, address, formula));
                                }
                            }
                        }
                    }
                }

                // Output results to console
                Console.WriteLine("=== INDIRECT Formula Report ===");
                if (indirectFormulas.Count == 0)
                {
                    Console.WriteLine("No formulas containing INDIRECT were found.");
                }
                else
                {
                    foreach (var entry in indirectFormulas)
                    {
                        Console.WriteLine($"Sheet: {entry.SheetName}, Cell: {entry.CellAddress}, Formula: {entry.Formula}");
                    }
                }

                // If an output file path was provided, write CSV report
                if (!string.IsNullOrWhiteSpace(outputPath))
                {
                    using (StreamWriter writer = new StreamWriter(outputPath, false))
                    {
                        // CSV header
                        writer.WriteLine("SheetName,CellAddress,Formula");
                        foreach (var entry in indirectFormulas)
                        {
                            // Escape double quotes in formula
                            string escapedFormula = entry.Formula.Replace("\"", "\"\"");
                            writer.WriteLine($"\"{entry.SheetName}\",\"{entry.CellAddress}\",\"{escapedFormula}\"");
                        }
                    }
                    Console.WriteLine($"Report successfully written to \"{outputPath}\".");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
