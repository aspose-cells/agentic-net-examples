using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace CircularReferenceDetector
{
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
                Console.WriteLine("Please provide a valid Excel file path as the first argument.");
                return;
            }

            // -----------------------------------------------------------------
            // Load workbook
            // -----------------------------------------------------------------
            Workbook workbook;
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
            // Build dependency graph (cell -> list of cells it directly depends on)
            // -----------------------------------------------------------------
            var graph = BuildDependencyGraph(workbook);

            // -----------------------------------------------------------------
            // Detect cycles (circular references)
            // -----------------------------------------------------------------
            var circularCells = DetectCircularReferences(graph);

            // -----------------------------------------------------------------
            // Generate report
            // -----------------------------------------------------------------
            if (circularCells.Count == 0)
            {
                Console.WriteLine("No circular references were found.");
            }
            else
            {
                string reportPath = Path.Combine(Path.GetDirectoryName(inputPath) ?? "", "CircularReferenceReport.csv");
                using (var writer = new StreamWriter(reportPath))
                {
                    writer.WriteLine("Worksheet,CellAddress,Formula");
                    foreach (var node in circularCells)
                    {
                        // node format: WorksheetName!A1
                        int exclPos = node.IndexOf('!');
                        string sheetName = node.Substring(0, exclPos);
                        string address = node.Substring(exclPos + 1);

                        Worksheet ws = workbook.Worksheets[sheetName];
                        Cell cell = ws.Cells[address];
                        string formula = cell.Formula ?? string.Empty;

                        writer.WriteLine($"{EscapeCsv(sheetName)},{EscapeCsv(address)},{EscapeCsv(formula)}");
                    }
                }

                Console.WriteLine($"Circular reference report generated at: {reportPath}");
                Console.WriteLine("Affected cells:");
                foreach (var node in circularCells)
                {
                    int exclPos = node.IndexOf('!');
                    string sheetName = node.Substring(0, exclPos);
                    string address = node.Substring(exclPos + 1);
                    Worksheet ws = workbook.Worksheets[sheetName];
                    Cell cell = ws.Cells[address];
                    Console.WriteLine($"{sheetName}!{address}  Formula: {cell.Formula}");
                }
            }
        }

        /// <summary>
        /// Builds a directed graph where each node is a cell (identified by "SheetName!A1")
        /// and edges point from a cell to each cell it directly references in its formula.
        /// </summary>
        private static Dictionary<string, List<string>> BuildDependencyGraph(Workbook workbook)
        {
            var graph = new Dictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);

            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;
                int maxRow = cells.MaxDataRow;
                int maxCol = cells.MaxDataColumn;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = cells[row, col];
                        if (cell == null) continue;

                        // Only consider cells that contain a formula
                        if (!string.IsNullOrEmpty(cell.Formula))
                        {
                            string currentNode = $"{sheet.Name}!{CellsHelper.CellIndexToName(row, col)}";

                            // Ensure node exists in graph
                            if (!graph.ContainsKey(currentNode))
                                graph[currentNode] = new List<string>();

                            // Get precedents (cells this formula depends on)
                            ReferredAreaCollection precedents = null;
                            try
                            {
                                precedents = cell.GetPrecedents();
                            }
                            catch
                            {
                                // If GetPrecedents throws (e.g., due to external links), ignore those references.
                                continue;
                            }

                            if (precedents == null) continue;

                            foreach (ReferredArea area in precedents)
                            {
                                // Skip external links – they cannot be part of a circular reference within this workbook
                                if (area.IsExternalLink) continue;

                                // Determine the worksheet the area belongs to
                                string refSheetName = string.IsNullOrEmpty(area.SheetName) ? sheet.Name : area.SheetName;
                                Worksheet refSheet = workbook.Worksheets[refSheetName];
                                if (refSheet == null) continue; // safety

                                for (int r = area.StartRow; r <= area.EndRow; r++)
                                {
                                    for (int c = area.StartColumn; c <= area.EndColumn; c++)
                                    {
                                        string precedentNode = $"{refSheet.Name}!{CellsHelper.CellIndexToName(r, c)}";
                                        graph[currentNode].Add(precedentNode);
                                    }
                                }
                            }
                        }
                    }
                }
            }

            return graph;
        }

        /// <summary>
        /// Detects all nodes that belong to at least one cycle in the directed graph.
        /// Returns a set of node identifiers (e.g., "Sheet1!A1").
        /// </summary>
        private static HashSet<string> DetectCircularReferences(Dictionary<string, List<string>> graph)
        {
            var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var recStack = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var circularNodes = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (var node in graph.Keys)
            {
                if (!visited.Contains(node))
                {
                    DFS(node, graph, visited, recStack, circularNodes);
                }
            }

            return circularNodes;
        }

        private static bool DFS(string node,
                                Dictionary<string, List<string>> graph,
                                HashSet<string> visited,
                                HashSet<string> recStack,
                                HashSet<string> circularNodes)
        {
            visited.Add(node);
            recStack.Add(node);

            if (graph.TryGetValue(node, out List<string> neighbours))
            {
                foreach (var neighbour in neighbours)
                {
                    // If neighbour is not part of the graph (e.g., a constant cell), skip
                    if (!graph.ContainsKey(neighbour))
                        continue;

                    if (!visited.Contains(neighbour))
                    {
                        if (DFS(neighbour, graph, visited, recStack, circularNodes))
                        {
                            circularNodes.Add(node);
                            return true;
                        }
                    }
                    else if (recStack.Contains(neighbour))
                    {
                        // Cycle detected
                        circularNodes.Add(neighbour);
                        circularNodes.Add(node);
                        return true;
                    }
                }
            }

            recStack.Remove(node);
            return false;
        }

        /// <summary>
        /// Escapes a CSV field by surrounding it with double quotes if needed.
        /// </summary>
        private static string EscapeCsv(string field)
        {
            if (field == null) return "";
            if (field.Contains(",") || field.Contains("\"") || field.Contains("\n"))
            {
                return $"\"{field.Replace("\"", "\"\"")}\"";
            }
            return field;
        }
    }
}