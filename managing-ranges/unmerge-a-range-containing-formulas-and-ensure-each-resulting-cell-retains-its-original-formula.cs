// Title: Unmerge a merged range while preserving each cell’s original formula using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells unmerge merged cells without losing formulas | preserve individual cell formulas after unmerging a range in Excel with Aspose.Cells | store and restore formulas when unmerging B2:D4 using Aspose.Cells .NET | recalculate workbook after unmerging cells that contain formulas in Aspose.Cells | how to keep formulas when splitting a merged range with Aspose.Cells C#
// Tags: unmerge range Aspose.Cells C# | preserve cell formulas Aspose.Cells | restore formulas after unmerge Aspose.Cells | calculate workbook formulas Aspose.Cells | Excel Xlsx unmerge merged cells Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace UnmergeFormulaDemo
{
    // The example loads an Excel workbook, checks if a specified merged range (e.g., B2:D4) is merged, captures any formulas present in each cell of that range, unmerges the range, restores the saved formulas to their original cells, recalculates all formulas, and saves the modified workbook as a new XLSX file.
    class Program
    {
        /// <param name="args">
        /// args[0] - path to the source Excel file (required)
        /// args[1] - path to the destination Excel file (optional, defaults to "output.xlsx")
        /// </param>
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: UnmergeFormulaDemo <source.xlsx> [output.xlsx]");
                return;
            }

            string sourcePath = args[0];
            string destPath = args.Length > 1 ? args[1] : "output.xlsx";

            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Error: Source file \"{sourcePath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(sourcePath);
                // Work with the first worksheet (adjust as needed)
                Worksheet worksheet = workbook.Worksheets[0];

                // Define the merged range you want to unmerge.
                // For demonstration we assume the merged area is B2:D4.
                // Adjust the address as required for your file.
                string startCell = "B2";
                string endCell   = "D4";

                // Use fully qualified type to avoid ambiguity with System.Range
                Aspose.Cells.Range mergedRange = worksheet.Cells.CreateRange(startCell, endCell);

                // Determine if the range is actually merged by checking the first cell
                bool isMerged = worksheet.Cells[startCell].IsMerged;

                if (!isMerged)
                {
                    Console.WriteLine($"The range {startCell}:{endCell} is not merged. No action required.");
                }
                else
                {
                    // Store original formulas for each cell in the range
                    Dictionary<string, string> cellFormulas = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

                    for (int row = mergedRange.FirstRow; row <= mergedRange.FirstRow + mergedRange.RowCount - 1; row++)
                    {
                        for (int col = mergedRange.FirstColumn; col <= mergedRange.FirstColumn + mergedRange.ColumnCount - 1; col++)
                        {
                            Cell cell = worksheet.Cells[row, col];
                            if (!string.IsNullOrEmpty(cell.Formula))
                            {
                                cellFormulas[cell.Name] = cell.Formula;
                            }
                        }
                    }

                    // Unmerge the range
                    mergedRange.UnMerge();
                    Console.WriteLine($"Range {startCell}:{endCell} has been unmerged.");

                    // Restore formulas to each cell that originally had one
                    foreach (var kvp in cellFormulas)
                    {
                        Cell targetCell = worksheet.Cells[kvp.Key];
                        targetCell.Formula = kvp.Value;
                    }

                    // Recalculate all formulas to reflect the restored state
                    workbook.CalculateFormula();
                    Console.WriteLine("Formulas restored and workbook recalculated.");
                }

                // Save the modified workbook
                workbook.Save(destPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{destPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
