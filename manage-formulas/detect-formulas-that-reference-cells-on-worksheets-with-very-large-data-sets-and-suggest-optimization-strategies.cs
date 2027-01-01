using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Revisions;

namespace FormulaOptimizationDemo
{
    class Program
    {
        // Thresholds that define a "very large" worksheet.
        // Adjust these values based on your environment and performance expectations.
        const int LargeRowThreshold = 50000;   // rows
        const int LargeColumnThreshold = 1000; // columns

        static void Main(string[] args)
        {
            // ------------------------------------------------------------
            // 1. Load the workbook
            // ------------------------------------------------------------
            string workbookPath = args.Length > 0 ? args[0] : "input.xlsx";

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                return;
            }

            Workbook workbook;
            try
            {
                workbook = new Workbook(workbookPath);
                Console.WriteLine($"Workbook '{Path.GetFileName(workbookPath)}' loaded successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading workbook: {ex.Message}");
                return;
            }

            // ------------------------------------------------------------
            // 2. Identify large worksheets
            // ------------------------------------------------------------
            var largeSheets = new HashSet<string>();
            WorksheetCollection worksheets = workbook.Worksheets;

            for (int i = 0; i < worksheets.Count; i++)
            {
                Worksheet ws = worksheets[i];
                int maxRow = ws.Cells.MaxDataRow + 1; // MaxDataRow is zero‑based
                int maxCol = ws.Cells.MaxDataColumn + 1; // MaxDataColumn is zero‑based

                if (maxRow >= LargeRowThreshold || maxCol >= LargeColumnThreshold)
                {
                    largeSheets.Add(ws.Name);
                    Console.WriteLine($"[Large Sheet Detected] '{ws.Name}' has {maxRow} rows and {maxCol} columns.");
                }
            }

            if (largeSheets.Count == 0)
            {
                Console.WriteLine("No worksheets exceed the defined large data thresholds.");
            }

            // ------------------------------------------------------------
            // 3. Scan formulas that reference large worksheets
            // ------------------------------------------------------------
            var problematicFormulas = new List<(string Sheet, string Cell, string Formula, string ReferencedSheet)>();

            for (int i = 0; i < worksheets.Count; i++)
            {
                Worksheet ws = worksheets[i];
                Cells cells = ws.Cells;

                // Iterate only through cells that contain formulas
                foreach (Cell cell in cells)
                {
                    if (!cell.IsFormula) continue;

                    try
                    {
                        // Get all precedent areas for this formula
                        ReferredAreaCollection precedents = cell.GetPrecedents();

                        foreach (ReferredArea area in precedents)
                        {
                            // The SheetName property may contain a single sheet or a range like "Sheet1:Sheet3"
                            // For simplicity, we split on ':' and check each sheet name.
                            string[] referencedSheets = area.SheetName.Split(new[] { ':' }, StringSplitOptions.RemoveEmptyEntries);

                            foreach (string refSheet in referencedSheets)
                            {
                                if (largeSheets.Contains(refSheet.Trim('\'', '\"')))
                                {
                                    problematicFormulas.Add((ws.Name, cell.Name, cell.Formula, refSheet));
                                    Console.WriteLine($"[Problem] Formula '{cell.Formula}' in {ws.Name}!{cell.Name} references large sheet '{refSheet}'.");
                                }
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error processing formula in {ws.Name}!{cell.Name}: {ex.Message}");
                    }
                }
            }

            // ------------------------------------------------------------
            // 4. Output optimization suggestions
            // ------------------------------------------------------------
            Console.WriteLine();
            Console.WriteLine("=== Optimization Suggestions ===");
            if (problematicFormulas.Count == 0)
            {
                Console.WriteLine("No formulas referencing large worksheets were found.");
            }
            else
            {
                foreach (var entry in problematicFormulas)
                {
                    Console.WriteLine();
                    Console.WriteLine($"Worksheet : {entry.Sheet}");
                    Console.WriteLine($"Cell      : {entry.Cell}");
                    Console.WriteLine($"Formula   : {entry.Formula}");
                    Console.WriteLine($"References: {entry.ReferencedSheet}");

                    Console.WriteLine("Suggested Optimizations:");
                    Console.WriteLine("  1. Use named ranges or structured tables on the large sheet to limit the calculation scope.");
                    Console.WriteLine("  2. Replace volatile functions (e.g., INDIRECT, OFFSET) with direct references where possible.");
                    Console.WriteLine("  3. Enable fast formula calculation (if supported by your Aspose.Cells version).");
                    Console.WriteLine("  4. If the formula does not need to be recalculated on every change, set calculation mode to Manual:");
                    Console.WriteLine("       workbook.Settings.CalcMode = CalculationMode.Manual;");
                    Console.WriteLine("       workbook.CalculateFormula(); // after all data is ready");
                    Console.WriteLine("  5. Consider moving heavy calculations to a separate helper worksheet that aggregates data using SUMIFS, INDEX/MATCH, etc., and then reference the aggregated result.");
                }
            }

            // ------------------------------------------------------------
            // 5. Apply a generic optimization (recalculate) and save
            // ------------------------------------------------------------
            try
            {
                // Recalculate formulas (fast calculation is applied automatically if supported)
                workbook.CalculateFormula();

                string outputPath = Path.Combine(Path.GetDirectoryName(workbookPath) ?? "", "Optimized_" + Path.GetFileName(workbookPath));
                workbook.Save(outputPath);
                Console.WriteLine();
                Console.WriteLine($"Optimized workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during optimization/save: {ex.Message}");
            }
        }
    }
}