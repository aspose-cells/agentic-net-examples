// Title: Generate a CSV report of Excel formula cells with their precedents and dependent counts using Aspose.Cells for .NET (C#)
// Common Searches: how to create a formula dependency CSV report with Aspose.Cells in C# | C# Aspose.Cells list each formula cell and its precedents | export Excel formula precedents and dependent counts to a CSV file using Aspose.Cells | Aspose.Cells GetPrecedents example for auditing formulas in .NET | C# code to calculate dependent cell count for each formula in a workbook | generate Excel formula audit CSV with Aspose.Cells library
// Tags: Aspose.Cells GetPrecedents CSV export | formula dependency audit .NET | Excel formula precedent extraction C# | dependent cell count Aspose.Cells | C# generate formula audit report | export workbook formula data to CSV

using System;
using System.IO;
using System.Collections.Generic;
using Aspose.Cells;

namespace FormulaAudit
{
    // The sample loads an Excel workbook with Aspose.Cells, iterates all worksheets to locate formula cells, retrieves each cell's precedents via GetPrecedents, builds dictionaries to record precedent lists and dependent counts (expanding ranges to individual cells), and writes a UTF‑8 CSV containing worksheet name, cell address, formula text, number of precedents, dependent count, and a semicolon‑separated list of precedent addresses.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: FormulaAudit.exe <inputWorkbookPath> <outputCsvPath>");
                return;
            }

            string inputPath = args[0];
            string outputCsvPath = args[1];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Dictionaries to hold audit data
                // Key: cell address (e.g., "Sheet1!A1")
                // Value: list of precedent addresses (as strings)
                var precedentsMap = new Dictionary<string, List<string>>();

                // Dependent count for each cell address
                var dependentCountMap = new Dictionary<string, int>();

                // First pass: collect all formula cells and their precedents
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;
                    foreach (Cell cell in cells)
                    {
                        if (!cell.IsFormula) continue;

                        string cellAddress = $"{sheet.Name}!{cell.Name}";

                        // Ensure entries exist in the maps
                        if (!precedentsMap.ContainsKey(cellAddress))
                            precedentsMap[cellAddress] = new List<string>();
                        if (!dependentCountMap.ContainsKey(cellAddress))
                            dependentCountMap[cellAddress] = 0;

                        // Get precedents (may be null)
                        ReferredAreaCollection refs = cell.GetPrecedents();
                        if (refs == null) continue;

                        foreach (ReferredArea area in refs)
                        {
                            // Build address or range string for the referred area
                            string start = CellsHelper.CellIndexToName(area.StartRow, area.StartColumn);
                            string end = CellsHelper.CellIndexToName(area.EndRow, area.EndColumn);
                            string areaAddress = area.IsArea ? $"{start}:{end}" : start;

                            // If the area refers to another sheet, prefix with sheet name
                            if (!string.IsNullOrEmpty(area.SheetName) && area.SheetName != sheet.Name)
                                areaAddress = $"{area.SheetName}!{areaAddress}";

                            precedentsMap[cellAddress].Add(areaAddress);

                            // Register the precedent cell/range in dependent map
                            // For dependent counting we only care about individual cells,
                            // so we expand the area to each cell address.
                            // This may be a bit costly for large ranges but keeps the logic simple.
                            for (int r = area.StartRow; r <= area.EndRow; r++)
                            {
                                for (int c = area.StartColumn; c <= area.EndColumn; c++)
                                {
                                    string precedentCellAddr = $"{area.SheetName ?? sheet.Name}!{CellsHelper.CellIndexToName(r, c)}";
                                    if (!dependentCountMap.ContainsKey(precedentCellAddr))
                                        dependentCountMap[precedentCellAddr] = 0;
                                    dependentCountMap[precedentCellAddr]++; // this cell depends on the precedent
                                }
                            }
                        }
                    }
                }

                // Second pass: write CSV
                using (var writer = new StreamWriter(outputCsvPath, false, System.Text.Encoding.UTF8))
                {
                    // Header
                    writer.WriteLine("Worksheet,Cell,Formula,PrecedentCount,DependentCount,Precedents");

                    foreach (var kvp in precedentsMap)
                    {
                        string fullAddress = kvp.Key; // e.g., "Sheet1!B4"
                        int exclIdx = fullAddress.IndexOf('!');
                        string sheetName = fullAddress.Substring(0, exclIdx);
                        string cellName = fullAddress.Substring(exclIdx + 1);

                        // Retrieve the cell to get its formula text
                        Worksheet sheet = workbook.Worksheets[sheetName];
                        Cell cell = sheet.Cells[cellName];

                        string formula = cell.Formula ?? string.Empty;
                        int precedentCount = kvp.Value.Count;
                        int dependentCount = dependentCountMap.ContainsKey(fullAddress) ? dependentCountMap[fullAddress] : 0;
                        string precedentsJoined = string.Join(";", kvp.Value);

                        // Escape commas in fields by surrounding with double quotes
                        string csvLine = $"\"{sheetName}\",\"{cellName}\",\"{formula}\",{precedentCount},{dependentCount},\"{precedentsJoined}\"";
                        writer.WriteLine(csvLine);
                    }
                }

                Console.WriteLine($"Audit CSV successfully written to \"{outputCsvPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred during processing: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
