using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace FormulaDependencyGraphDemo
{
    class Program
    {
        /// <summary>
        /// Entry point of the demo.
        /// </summary>
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "dependency_graph.txt";

            Workbook workbook = null;

            // Load existing workbook or create a sample one.
            if (File.Exists(inputPath))
            {
                try
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook: {ex.Message}");
                    return;
                }
            }
            else
            {
                Console.WriteLine($"File \"{inputPath}\" not found. Creating a sample workbook with formulas.");
                workbook = CreateSampleWorkbook();
                try
                {
                    workbook.Save(inputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Sample workbook saved to \"{inputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to save sample workbook: {ex.Message}");
                    return;
                }
            }

            // Calculate all formulas.
            try
            {
                workbook.CalculateFormula();
                Console.WriteLine("All formulas have been calculated.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during formula calculation: {ex.Message}");
                return;
            }

            // Extract the formula dependency graph.
            Dictionary<string, List<string>> dependencyGraph;
            try
            {
                dependencyGraph = ExtractFormulaDependencyGraph(workbook);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error extracting dependency graph: {ex.Message}");
                return;
            }

            // Log the graph.
            try
            {
                LogDependencyGraph(dependencyGraph, outputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error logging dependency graph: {ex.Message}");
            }
        }

        /// <summary>
        /// Creates a simple workbook with inter‑dependent formulas.
        /// </summary>
        private static Workbook CreateSampleWorkbook()
        {
            var wb = new Workbook();
            var ws = wb.Worksheets[0];
            ws.Name = "Demo";

            ws.Cells["A1"].PutValue(10);
            ws.Cells["A2"].PutValue(20);
            ws.Cells["A3"].PutValue(30);
            ws.Cells["B1"].PutValue(5);
            ws.Cells["B2"].PutValue(15);
            ws.Cells["B3"].PutValue(25);

            ws.Cells["C1"].Formula = "=SUM(A1:A3)";
            ws.Cells["C2"].Formula = "=AVERAGE(B1:B3)";
            ws.Cells["C3"].Formula = "=C1 + C2";
            ws.Cells["D1"].Formula = "=C3 * 2";

            var ws2 = wb.Worksheets.Add("Second");
            ws2.Cells["A1"].PutValue(100);
            ws2.Cells["A2"].Formula = "=Demo!D1 + A1";

            return wb;
        }

        /// <summary>
        /// Builds a dictionary where each key is a cell identifier (e.g., "Sheet1!A1")
        /// and the value is a list of cells it directly depends on.
        /// </summary>
        private static Dictionary<string, List<string>> ExtractFormulaDependencyGraph(Workbook workbook)
        {
            var graph = new Dictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);

            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;
                foreach (Cell cell in cells)
                {
                    if (!cell.IsFormula) continue;

                    // Get precedents as a collection of ReferredArea objects.
                    ReferredAreaCollection precedents = cell.GetPrecedents();

                    string currentCell = $"{sheet.Name}!{cell.Name}";
                    if (!graph.ContainsKey(currentCell))
                        graph[currentCell] = new List<string>();

                    if (precedents != null)
                    {
                        foreach (ReferredArea area in precedents)
                        {
                            // Convert each area to individual cell addresses.
                            for (int r = area.StartRow; r <= area.EndRow; r++)
                            {
                                for (int c = area.StartColumn; c <= area.EndColumn; c++)
                                {
                                    string addr = CellsHelper.CellIndexToName(r, c);
                                    // ReferredArea in this API version does not expose sheet name,
                                    // so we assume the precedent is on the same sheet.
                                    string qualified = $"{sheet.Name}!{addr}";
                                    graph[currentCell].Add(qualified);
                                }
                            }
                        }
                    }
                }
            }

            return graph;
        }

        /// <summary>
        /// Writes the dependency graph to the console and to a text file.
        /// </summary>
        private static void LogDependencyGraph(Dictionary<string, List<string>> graph, string outputPath)
        {
            using (var writer = new StreamWriter(outputPath, false))
            {
                writer.WriteLine("Formula Dependency Graph");
                writer.WriteLine("========================");
                Console.WriteLine("Formula Dependency Graph");
                Console.WriteLine("========================");

                foreach (var kvp in graph)
                {
                    string cell = kvp.Key;
                    List<string> deps = kvp.Value;

                    string line = deps.Count > 0
                        ? $"{cell} depends on: {string.Join(", ", deps)}"
                        : $"{cell} has no precedents (constant or external reference).";

                    writer.WriteLine(line);
                    Console.WriteLine(line);
                }
            }

            Console.WriteLine();
            Console.WriteLine($"Dependency graph has been saved to \"{outputPath}\".");
        }
    }
}