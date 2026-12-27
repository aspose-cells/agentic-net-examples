using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using Aspose.Cells;

namespace FormulaTreeExport
{
    // Simple model representing a node in the formula tree
    public class FormulaNode
    {
        public string Address { get; set; } = string.Empty;          // e.g. Sheet1!A1
        public string? Formula { get; set; } = null;                // raw formula string (if any)
        public List<FormulaNode> Children { get; set; } = new List<FormulaNode>();
    }

    class Program
    {
        // Entry point
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 1)
            {
                Console.WriteLine("Usage: FormulaTreeExport <inputWorkbookPath> [outputJsonPath]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length >= 2 ? args[1] : "formulaTree.json";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook (wrapped in try‑catch for safety)
                Workbook workbook = new Workbook(inputPath);

                // Dictionaries to hold nodes and child relationships
                var nodeMap = new Dictionary<string, FormulaNode>(StringComparer.OrdinalIgnoreCase);
                var childSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                // First pass: create nodes for all formula cells and record their direct children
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

                            // Identify formula cells
                            if (!string.IsNullOrEmpty(cell.Formula))
                            {
                                string address = $"{sheet.Name}!{cell.Name}";

                                // Ensure node exists
                                if (!nodeMap.TryGetValue(address, out FormulaNode node))
                                {
                                    node = new FormulaNode { Address = address, Formula = cell.Formula };
                                    nodeMap[address] = node;
                                }
                                else
                                {
                                    node.Formula = cell.Formula; // update if previously placeholder
                                }

                                // Retrieve precedents (cells referenced by this formula)
                                ReferredAreaCollection precedents = null;
                                try
                                {
                                    precedents = cell.GetPrecedents();
                                }
                                catch (Exception ex)
                                {
                                    // Some formulas may not expose precedents (e.g., external references)
                                    Console.WriteLine($"Warning: Unable to get precedents for {address}. {ex.Message}");
                                }

                                if (precedents != null)
                                {
                                    foreach (ReferredArea area in precedents)
                                    {
                                        // Aspose.Cells versions may not expose the worksheet name directly.
                                        // For simplicity, assume the precedent area belongs to the current sheet.
                                        Worksheet refSheet = sheet;

                                        Cells refCells = refSheet.Cells;

                                        for (int r = area.StartRow; r <= area.EndRow; r++)
                                        {
                                            for (int c = area.StartColumn; c <= area.EndColumn; c++)
                                            {
                                                Cell childCell = refCells[r, c];
                                                if (childCell == null) continue;

                                                string childAddress = $"{refSheet.Name}!{childCell.Name}";
                                                childSet.Add(childAddress); // mark as child

                                                // Ensure child node exists (may be a plain value or another formula)
                                                if (!nodeMap.TryGetValue(childAddress, out FormulaNode childNode))
                                                {
                                                    childNode = new FormulaNode
                                                    {
                                                        Address = childAddress,
                                                        Formula = string.IsNullOrEmpty(childCell.Formula) ? null : childCell.Formula
                                                    };
                                                    nodeMap[childAddress] = childNode;
                                                }

                                                // Add relationship
                                                node.Children.Add(childNode);
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }
                }

                // Determine root nodes (those that are never a child of another formula)
                var rootNodes = new List<FormulaNode>();
                foreach (var kvp in nodeMap)
                {
                    if (!childSet.Contains(kvp.Key))
                    {
                        rootNodes.Add(kvp.Value);
                    }
                }

                // If no explicit roots (e.g., circular references), fall back to all nodes
                if (rootNodes.Count == 0)
                {
                    rootNodes.AddRange(nodeMap.Values);
                }

                // Serialize to JSON with indentation
                var jsonOptions = new JsonSerializerOptions { WriteIndented = true };
                string json = JsonSerializer.Serialize(rootNodes, jsonOptions);
                File.WriteAllText(outputPath, json);
                Console.WriteLine($"Formula tree exported successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error processing workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}