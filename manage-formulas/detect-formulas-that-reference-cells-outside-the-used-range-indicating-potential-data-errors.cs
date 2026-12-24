using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Determine the workbook file to analyze
        string filePath;
        if (args.Length > 0)
        {
            filePath = args[0];
        }
        else
        {
            Console.Write("Enter the full path to the Excel file: ");
            filePath = Console.ReadLine();
        }

        if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
        {
            Console.WriteLine("Error: The specified file does not exist.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(filePath);
            bool foundIssues = false;

            // Iterate through each worksheet
            for (int wsIndex = 0; wsIndex < workbook.Worksheets.Count; wsIndex++)
            {
                Worksheet worksheet = workbook.Worksheets[wsIndex];
                Cells cells = worksheet.Cells;

                // Determine the used range (zero‑based indices)
                int maxDataRow = cells.MaxDataRow;      // last row that contains data
                int maxDataColumn = cells.MaxDataColumn; // last column that contains data

                // Scan all cells that contain a formula
                foreach (Cell cell in cells)
                {
                    if (string.IsNullOrEmpty(cell.Formula))
                        continue; // not a formula cell

                    // Get all areas that this formula refers to
                    ReferredAreaCollection precedents = cell.GetPrecedents();
                    if (precedents == null)
                        continue;

                    foreach (ReferredArea area in precedents)
                    {
                        // Only evaluate areas that belong to the same worksheet.
                        // Cross‑sheet references are handled separately and are not considered errors here.
                        if (!string.Equals(area.SheetName, worksheet.Name, StringComparison.OrdinalIgnoreCase))
                            continue;

                        bool outOfRow = area.EndRow > maxDataRow;
                        bool outOfColumn = area.EndColumn > maxDataColumn;

                        if (outOfRow || outOfColumn)
                        {
                            foundIssues = true;
                            Console.WriteLine($"[Potential Error] Worksheet \"{worksheet.Name}\", Cell {cell.Name}");
                            Console.WriteLine($"    Formula : {cell.Formula}");
                            Console.WriteLine($"    Refers to area: {CellsHelper.CellIndexToName(area.StartRow, area.StartColumn)}" +
                                              $"{(area.IsArea ? $":{CellsHelper.CellIndexToName(area.EndRow, area.EndColumn)}" : "")}");
                            Console.WriteLine($"    Used range ends at row {maxDataRow} (zero‑based) and column {maxDataColumn}.");
                            Console.WriteLine($"    Issue   : {(outOfRow ? "Row exceeds used range. " : "")}" +
                                              $"{(outOfColumn ? "Column exceeds used range." : "")}");
                            Console.WriteLine();
                        }
                    }
                }
            }

            if (!foundIssues)
            {
                Console.WriteLine("No formulas reference cells outside the used range.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An exception occurred while processing the workbook: {ex.Message}");
        }
    }
}