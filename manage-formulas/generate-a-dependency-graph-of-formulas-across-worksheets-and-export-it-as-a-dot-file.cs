using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace FormulaDependencyGraph
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Expected arguments:
        ///   1. Path to the source Excel workbook (required)
        ///   2. Path to the output DOT file (optional, defaults to "formula_graph.dot" in the current directory)
        /// </summary>
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length < 1)
                {
                    Console.WriteLine("Usage: FormulaDependencyGraph <input.xlsx> [output.dot]");
                    return;
                }

                string inputPath = args[0];
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                string outputPath = args.Length >= 2 ? args[1] : Path.Combine(Directory.GetCurrentDirectory(), "formula_graph.dot");

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Prepare collections for nodes and edges
                var nodes = new HashSet<string>();
                var edges = new HashSet<string>();

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    string sheetName = sheet.Name;

                    // Iterate through all cells in the worksheet
                    foreach (Cell cell in sheet.Cells)
                    {
                        // Process only cells that contain a formula
                        if (!string.IsNullOrEmpty(cell.Formula))
                        {
                            string targetNode = $"{Escape(sheetName)}!{Escape(CellsHelper.CellIndexToName(cell.Row, cell.Column))}";
                            nodes.Add(targetNode);

                            // Get the cells/ranges that this formula depends on
                            ReferredAreaCollection precedents = cell.GetPrecedents();

                            if (precedents != null)
                            {
                                foreach (ReferredArea area in precedents)
                                {
                                    // Determine the sheet where the precedent resides
                                    string precedentSheet = string.IsNullOrEmpty(area.SheetName) ? sheetName : area.SheetName;

                                    // Enumerate all cells inside the referred area
                                    int startRow = area.StartRow;
                                    int endRow = area.EndRow;
                                    int startCol = area.StartColumn;
                                    int endCol = area.EndColumn;

                                    // If the area is not an explicit range (single cell), treat start==end
                                    if (!area.IsArea)
                                    {
                                        endRow = startRow;
                                        endCol = startCol;
                                    }

                                    for (int r = startRow; r <= endRow; r++)
                                    {
                                        for (int c = startCol; c <= endCol; c++)
                                        {
                                            string sourceNode = $"{Escape(precedentSheet)}!{Escape(CellsHelper.CellIndexToName(r, c))}";
                                            nodes.Add(sourceNode);
                                            edges.Add($"    \"{sourceNode}\" -> \"{targetNode}\";");
                                        }
                                    }
                                }
                            }
                        }
                    }
                }

                // Write the DOT file
                using (var writer = new StreamWriter(outputPath, false, Encoding.UTF8))
                {
                    writer.WriteLine("digraph FormulaDependencyGraph {");
                    writer.WriteLine("    rankdir=LR;"); // Left‑to‑right layout (optional)

                    // Optionally declare nodes (not strictly required for DOT, but makes the file clearer)
                    foreach (string node in nodes)
                    {
                        writer.WriteLine($"    \"{node}\";");
                    }

                    // Write edges
                    foreach (string edge in edges)
                    {
                        writer.WriteLine(edge);
                    }

                    writer.WriteLine("}");
                }

                Console.WriteLine($"Dependency graph successfully written to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unhandled exception: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Escapes double quotes and backslashes for DOT identifiers.
        /// </summary>
        private static string Escape(string text)
        {
            if (string.IsNullOrEmpty(text))
                return string.Empty;

            return text.Replace("\\", "\\\\").Replace("\"", "\\\"");
        }
    }
}