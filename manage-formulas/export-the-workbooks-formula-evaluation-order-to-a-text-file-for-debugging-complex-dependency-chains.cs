using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Aspose.Cells;

namespace FormulaEvaluationOrderExport
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// </summary>
        static void Main(string[] args)
        {
            // Path to the workbook to analyse. Change as needed or pass as first argument.
            string workbookPath = args.Length > 0 ? args[0] : "input.xlsx";
            // Path to the output text file.
            string outputPath = "FormulaEvaluationOrder.txt";

            try
            {
                // Ensure the workbook exists; if not, create a demo workbook.
                if (!File.Exists(workbookPath))
                {
                    CreateDemoWorkbook(workbookPath);
                    Console.WriteLine($"Demo workbook created at '{workbookPath}'.");
                }

                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);

                // Force calculation so that all formulas are up‑to‑date.
                workbook.CalculateFormula();

                // Build dependency graph.
                var graph = BuildFormulaDependencyGraph(workbook);

                // Perform topological sort to obtain evaluation order.
                List<string> evaluationOrder = TopologicalSort(graph);

                // Write the order to a text file.
                File.WriteAllLines(outputPath, evaluationOrder);
                Console.WriteLine($"Formula evaluation order exported to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a simple workbook with a few inter‑dependent formulas for demonstration purposes.
        /// </summary>
        private static void CreateDemoWorkbook(string path)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            // Simple data.
            cells["A1"].PutValue(10);
            cells["A2"].PutValue(20);
            cells["A3"].PutValue(30);

            // Formulas that depend on each other.
            cells["B1"].Formula = "=A1+A2";          // depends on A1, A2
            cells["B2"].Formula = "=B1*2";           // depends on B1
            cells["B3"].Formula = "=SUM(A1:A3)";     // depends on A1, A2, A3
            cells["C1"].Formula = "=B2+B3";          // depends on B2, B3

            wb.Save(path, SaveFormat.Xlsx);
        }

        /// <summary>
        /// Builds a directed graph where each node is a formula cell address (e.g., "Sheet1!B1")
        /// and an edge A → B means cell A must be evaluated before cell B.
        /// </summary>
        private static Dictionary<string, HashSet<string>> BuildFormulaDependencyGraph(Workbook workbook)
        {
            // Graph: key = node, value = set of nodes that depend on the key (outgoing edges).
            var graph = new Dictionary<string, HashSet<string>>(StringComparer.OrdinalIgnoreCase);
            // In‑degree map for Kahn's algorithm.
            var indegree = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

            // First pass: collect all formula cells.
            var formulaCells = new List<(Worksheet sheet, Cell cell)>();
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                foreach (Cell cell in sheet.Cells)
                {
                    if (!string.IsNullOrEmpty(cell.Formula))
                    {
                        formulaCells.Add((sheet, cell));
                        string nodeKey = GetFullAddress(sheet, cell);
                        if (!graph.ContainsKey(nodeKey))
                            graph[nodeKey] = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                        if (!indegree.ContainsKey(nodeKey))
                            indegree[nodeKey] = 0;
                    }
                }
            }

            // Second pass: for each formula cell, add edges from its precedent formula cells.
            foreach (var (sheet, cell) in formulaCells)
            {
                string dependentKey = GetFullAddress(sheet, cell);
                ReferredAreaCollection precedents = cell.GetPrecedents();

                if (precedents == null) continue;

                foreach (ReferredArea area in precedents)
                {
                    // Enumerate every cell inside the referred area.
                    for (int r = area.StartRow; r <= area.EndRow; r++)
                    {
                        for (int c = area.StartColumn; c <= area.EndColumn; c++)
                        {
                            // Resolve the actual cell object.
                            Cell precedentCell = sheet.Cells[r, c];
                            // If the precedent cell itself contains a formula, it is a dependency.
                            if (!string.IsNullOrEmpty(precedentCell.Formula))
                            {
                                string precedentKey = GetFullAddress(sheet, precedentCell);
                                // Ensure the precedent node exists in the graph.
                                if (!graph.ContainsKey(precedentKey))
                                    graph[precedentKey] = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                                if (!indegree.ContainsKey(precedentKey))
                                    indegree[precedentKey] = 0;

                                // Add edge: precedent → dependent.
                                if (graph[precedentKey].Add(dependentKey))
                                {
                                    indegree[dependentKey]++; // increase in‑degree of dependent.
                                }
                            }
                        }
                    }
                }
            }

            // Store indegree map inside the graph for later use (as a hidden entry).
            // We'll pass it separately to the topological sort method.
            // To keep the method signatures clean, we attach it via a closure.
            // The TopologicalSort method will accept both dictionaries.
            // For simplicity, we embed indegree into a static field.
            _indegreeMap = indegree;
            return graph;
        }

        // Holds indegree information for the current graph (used by TopologicalSort).
        private static Dictionary<string, int> _indegreeMap;

        /// <summary>
        /// Performs a topological sort (Kahn's algorithm) on the dependency graph.
        /// Returns a list of cell addresses in the order they should be evaluated.
        /// </summary>
        private static List<string> TopologicalSort(Dictionary<string, HashSet<string>> graph)
        {
            var indegree = new Dictionary<string, int>(_indegreeMap, StringComparer.OrdinalIgnoreCase);
            var queue = new Queue<string>();
            var result = new List<string>();

            // Enqueue nodes with zero indegree.
            foreach (var kvp in indegree)
            {
                if (kvp.Value == 0)
                    queue.Enqueue(kvp.Key);
            }

            while (queue.Count > 0)
            {
                string node = queue.Dequeue();
                result.Add(node);

                foreach (string dependent in graph[node])
                {
                    indegree[dependent]--;
                    if (indegree[dependent] == 0)
                        queue.Enqueue(dependent);
                }
            }

            // Detect cycles.
            if (result.Count != indegree.Count)
            {
                var remaining = indegree.Where(kvp => kvp.Value > 0).Select(kvp => kvp.Key);
                throw new InvalidOperationException(
                    "Cyclic formula dependencies detected among the following cells: " +
                    string.Join(", ", remaining));
            }

            return result;
        }

        /// <summary>
        /// Returns a fully qualified address like "Sheet1!B2".
        /// </summary>
        private static string GetFullAddress(Worksheet sheet, Cell cell)
        {
            string sheetName = sheet.Name;
            string cellName = CellsHelper.CellIndexToName(cell.Row, cell.Column);
            return $"{sheetName}!{cellName}";
        }
    }
}