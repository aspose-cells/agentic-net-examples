using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Path to the workbook to audit
        string workbookPath = args.Length > 0 ? args[0] : "input.xlsx";

        if (!File.Exists(workbookPath))
        {
            Console.WriteLine($"Error: File not found - {workbookPath}");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(workbookPath);

            // Gather hidden worksheet names
            HashSet<string> hiddenSheets = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (Worksheet ws in workbook.Worksheets)
            {
                if (!ws.IsVisible)
                {
                    hiddenSheets.Add(ws.Name);
                }
            }

            if (hiddenSheets.Count == 0)
            {
                Console.WriteLine("No hidden worksheets found. Audit complete.");
                return;
            }

            Console.WriteLine("Hidden worksheets detected:");
            foreach (var name in hiddenSheets)
                Console.WriteLine($" - {name}");
            Console.WriteLine();

            // List to store findings
            List<string> findings = new List<string>();

            // Scan all worksheets for formulas that reference hidden sheets
            foreach (Worksheet ws in workbook.Worksheets)
            {
                Cells cells = ws.Cells;
                int maxRow = cells.MaxDataRow;
                int maxCol = cells.MaxDataColumn;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = cells[row, col];
                        if (cell == null) continue;

                        string formula = cell.Formula;
                        if (string.IsNullOrEmpty(formula)) continue; // Not a formula cell

                        // Get all precedent areas for this formula
                        ReferredAreaCollection precedents = cell.GetPrecedents();
                        if (precedents == null) continue;

                        foreach (ReferredArea area in precedents)
                        {
                            // The SheetName may represent a single sheet or a range like "Sheet1:Sheet3"
                            string sheetName = area.SheetName;
                            if (string.IsNullOrEmpty(sheetName)) continue;

                            // Split possible multi‑sheet references
                            string[] referencedSheets = sheetName.Split(new[] { ':' }, StringSplitOptions.RemoveEmptyEntries);
                            foreach (string refSheet in referencedSheets)
                            {
                                if (hiddenSheets.Contains(refSheet.Trim()))
                                {
                                    string cellAddress = CellsHelper.CellIndexToName(row, col);
                                    findings.Add($"Formula cell {cellAddress} in worksheet \"{ws.Name}\" references hidden worksheet \"{refSheet.Trim()}\" (Formula: {formula})");
                                }
                            }
                        }
                    }
                }
            }

            // Output results
            if (findings.Count == 0)
            {
                Console.WriteLine("No formulas referencing hidden worksheets were found.");
            }
            else
            {
                Console.WriteLine("Formulas referencing hidden worksheets:");
                foreach (string line in findings)
                {
                    Console.WriteLine(line);
                }
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
        }
    }
}