// Title: Generate a Text Report of Circular Reference Cells and Their Formulas Using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells how to list cells that cause circular reference errors | create a circular reference detection report with cell addresses in .NET | Aspose.Cells calculate formulas and capture circular reference exceptions | extract formula and sheet name from circular reference exception in Excel using Aspose | remove circular reference formulas programmatically with Aspose.Cells
// Tags: circular reference analysis Aspose.Cells | parse CellsException for cell address | clear formula to break circular reference chain | generate Excel circular reference text report | iterative workbook.CalculateFormula error handling

using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace CircularReferenceReporter
{
    // The example loads an Excel workbook with Aspose.Cells, repeatedly invokes CalculateFormula, catches CellsException for circular references, extracts the offending cell address via regex, records the worksheet name, address, and formula, clears the formula to break the loop, and continues until calculation succeeds. Finally it writes a formatted UTF‑8 text report listing all detected circular‑reference cells and their formulas.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: CircularReferenceReporter.exe <input.xlsx> <report.txt>");
                return;
            }

            string inputPath = args[0];
            string reportPath = args[1];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // List to hold information about cells that participate in circular references
                List<(string SheetName, string Address, string Formula)> circularCells = new List<(string, string, string)>();

                // Regular expression to extract cell address from exception messages.
                // Aspose.Cells typically reports: "Circular reference found at cell A1"
                Regex addressRegex = new Regex(@"cell\s+([A-Z]+\d+)", RegexOptions.IgnoreCase);

                // Loop: try to calculate the whole workbook. When a circular reference exception is thrown,
                // capture the offending cell, clear its formula (so the next iteration can discover other circles),
                // and continue until calculation succeeds without exception.
                while (true)
                {
                    try
                    {
                        workbook.CalculateFormula();
                        // No exception – all circular references have been handled.
                        break;
                    }
                    catch (CellsException ex)
                    {
                        // Attempt to locate the cell address inside the exception message.
                        Match match = addressRegex.Match(ex.Message);
                        if (!match.Success)
                        {
                            // If we cannot parse the address, rethrow – something unexpected happened.
                            Console.WriteLine("Unable to parse cell address from exception message:");
                            Console.WriteLine(ex.Message);
                            throw;
                        }

                        string address = match.Groups[1].Value; // e.g., "A1"

                        bool found = false;
                        // Search all worksheets for the cell with this address that still has a formula.
                        foreach (Worksheet ws in workbook.Worksheets)
                        {
                            Cell cell = ws.Cells[address];
                            if (cell != null && cell.IsFormula)
                            {
                                circularCells.Add((ws.Name, address, cell.Formula));
                                // Remove the formula to break the circular chain for the next iteration.
                                cell.Formula = null;
                                found = true;
                                break;
                            }
                        }

                        if (!found)
                        {
                            // If we didn't find a formula cell, something is inconsistent.
                            Console.WriteLine($"Circular reference reported at {address}, but no formula cell was found.");
                            break;
                        }
                    }
                }

                // Generate the report.
                StringBuilder sb = new StringBuilder();
                sb.AppendLine("Circular Reference Report");
                sb.AppendLine($"Generated on: {DateTime.Now}");
                sb.AppendLine($"Source workbook: {Path.GetFullPath(inputPath)}");
                sb.AppendLine();

                if (circularCells.Count == 0)
                {
                    sb.AppendLine("No circular references were detected.");
                }
                else
                {
                    sb.AppendLine($"Total circular reference cells detected: {circularCells.Count}");
                    sb.AppendLine();

                    foreach (var entry in circularCells)
                    {
                        sb.AppendLine($"Worksheet: {entry.SheetName}");
                        sb.AppendLine($"Cell     : {entry.Address}");
                        sb.AppendLine($"Formula  : {entry.Formula}");
                        sb.AppendLine(new string('-', 40));
                    }
                }

                // Write the report to the specified file.
                File.WriteAllText(reportPath, sb.ToString(), Encoding.UTF8);
                Console.WriteLine($"Report written to \"{Path.GetFullPath(reportPath)}\".");
            }
            catch (Exception e)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(e.ToString());
            }
        }
    }
}
