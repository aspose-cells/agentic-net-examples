using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace IndirectFormulaScanner
{
    class Program
    {
        /// <summary>
        /// Entry point. Expects a single argument: path to the Excel file to analyze.
        /// If no argument is supplied, a demo workbook with INDIRECT formulas is created and analyzed.
        /// </summary>
        static void Main(string[] args)
        {
            try
            {
                Workbook workbook;
                string sourcePath;

                if (args.Length > 0 && System.IO.File.Exists(args[0]))
                {
                    sourcePath = args[0];
                    workbook = new Workbook(sourcePath);
                    Console.WriteLine($"Loaded workbook: {sourcePath}");
                }
                else
                {
                    // Create a demo workbook with a few INDIRECT formulas
                    sourcePath = "DemoIndirect.xlsx";
                    workbook = CreateDemoWorkbook();
                    workbook.Save(sourcePath, SaveFormat.Xlsx);
                    Console.WriteLine($"No valid input file supplied. Created demo workbook: {sourcePath}");
                }

                // Scan for INDIRECT formulas
                var indirectFormulas = FindIndirectFormulas(workbook);

                // Report results
                Console.WriteLine();
                Console.WriteLine("=== INDIRECT Formula Scan Report ===");
                Console.WriteLine($"Total worksheets scanned: {workbook.Worksheets.Count}");
                Console.WriteLine($"Formulas containing INDIRECT: {indirectFormulas.Count}");
                Console.WriteLine();

                foreach (var entry in indirectFormulas)
                {
                    Console.WriteLine($"Worksheet: {entry.WorksheetName}");
                    Console.WriteLine($"Cell: {entry.CellName}");
                    Console.WriteLine($"Formula: {entry.Formula}");
                    Console.WriteLine();
                }

                if (indirectFormulas.Count > 0)
                {
                    Console.WriteLine("NOTE:");
                    Console.WriteLine("- INDIRECT is a volatile function. Every time the workbook recalculates,");
                    Console.WriteLine("  all INDIRECT formulas are re‑evaluated regardless of whether their inputs changed.");
                    Console.WriteLine("- Excessive use of INDIRECT can dramatically increase calculation time, especially");
                    Console.WriteLine("  in large workbooks or when combined with other volatile functions (e.g., OFFSET, NOW).");
                    Console.WriteLine("- Consider replacing INDIRECT with direct references or using structured tables");
                    Console.WriteLine("  where possible to improve performance.");
                }
                else
                {
                    Console.WriteLine("No INDIRECT formulas were found. Your workbook is free from this particular performance risk.");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Scans all worksheets in the given workbook and returns a list of cells whose formulas contain the word INDIRECT.
        /// </summary>
        private static List<IndirectFormulaInfo> FindIndirectFormulas(Workbook workbook)
        {
            var result = new List<IndirectFormulaInfo>();

            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;

                // Use the maximum used row/column to limit iteration.
                int maxRow = cells.MaxDataRow;
                int maxCol = cells.MaxDataColumn;

                // If the sheet is empty, MaxDataRow/Column are -1; skip.
                if (maxRow < 0 || maxCol < 0)
                    continue;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = cells[row, col];
                        if (cell == null)
                            continue;

                        string formula = cell.Formula;
                        if (!string.IsNullOrEmpty(formula) &&
                            formula.IndexOf("INDIRECT", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            result.Add(new IndirectFormulaInfo
                            {
                                WorksheetName = sheet.Name,
                                CellName = cell.Name,
                                Formula = formula
                            });
                        }
                    }
                }
            }

            return result;
        }

        /// <summary>
        /// Creates a small workbook containing a few INDIRECT formulas for demonstration purposes.
        /// </summary>
        private static Workbook CreateDemoWorkbook()
        {
            var wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Name = "Demo";

            // Simple data
            ws.Cells["A1"].PutValue(10);
            ws.Cells["A2"].PutValue(20);
            ws.Cells["B1"].PutValue("A1");
            ws.Cells["B2"].PutValue("A2");

            // INDIRECT formulas
            ws.Cells["C1"].Formula = "=INDIRECT(B1)"; // refers to A1
            ws.Cells["C2"].Formula = "=INDIRECT(B2)"; // refers to A2
            ws.Cells["D1"].Formula = "=SUM(INDIRECT(\"A1:A2\"))"; // volatile sum

            // Non‑INDIRECT formula for contrast
            ws.Cells["E1"].Formula = "=SUM(A1:A2)";

            return wb;
        }

        /// <summary>
        /// Simple DTO to hold information about a cell containing an INDIRECT formula.
        /// </summary>
        private class IndirectFormulaInfo
        {
            public string WorksheetName { get; set; }
            public string CellName { get; set; }
            public string Formula { get; set; }
        }
    }
}