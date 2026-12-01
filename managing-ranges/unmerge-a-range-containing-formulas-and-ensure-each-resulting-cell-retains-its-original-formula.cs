// Title: How to unmerge a merged range and keep each cell’s original formula using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# unmerge merged cells while preserving formulas | copy formula from merged cell to each cell before unmerge using Aspose.Cells | retain original formula after unmerging a range in a .NET Excel workbook | unmerge range B2:D4 and keep formula in each cell with Aspose.Cells | propagate top‑left cell formula to all cells of a merged area in C#
// Tags: unmerge range retain formulas Aspose.Cells | copy top-left formula to merged area C# | worksheet.Cells unmerge with formula propagation .NET | calculate formulas after unmerge Aspose.Cells | Excel workbook unmerge merged cells C#

using System;
using System.IO;
using Aspose.Cells;

// Loads an Excel file, checks a specified merged range, captures the top‑left cell's formula or value, writes it to every cell in the range, unmerges the cells, recalculates formulas, and saves the updated workbook.
class Program
{
    static void Main()
    {
        // Paths for input and output workbooks.
        const string inputPath = "input.xlsx";
        const string outputPath = "output_unmerged.xlsx";

        // Verify that the input file exists to avoid FileNotFoundException.
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Input file not found: {inputPath}");
            return;
        }

        try
        {
            // Load the workbook.
            Workbook workbook = new Workbook(inputPath);
            Worksheet worksheet = workbook.Worksheets[0];

            // Define the merged range that contains formulas.
            string startCell = "B2";
            string endCell   = "D4";

            // Create a Range object for the merged area (use full namespace to avoid ambiguity).
            Aspose.Cells.Range mergedRange = worksheet.Cells.CreateRange(startCell, endCell);

            // Check if the top‑left cell of the range is actually merged.
            if (!worksheet.Cells[startCell].IsMerged)
            {
                Console.WriteLine($"The cell {startCell} is not merged. No action required.");
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to {outputPath}");
                return;
            }

            // Capture the original formula (or value) from the top‑left cell.
            Cell topLeftCell = worksheet.Cells[startCell];
            string originalFormula = topLeftCell.Formula;
            string originalValue   = topLeftCell.StringValue; // fallback for non‑formula cells.

            // Assign the captured formula/value to every cell in the merged area.
            for (int row = mergedRange.FirstRow; row < mergedRange.FirstRow + mergedRange.RowCount; row++)
            {
                for (int col = mergedRange.FirstColumn; col < mergedRange.FirstColumn + mergedRange.ColumnCount; col++)
                {
                    Cell cell = worksheet.Cells[row, col];
                    if (!string.IsNullOrEmpty(originalFormula))
                    {
                        cell.Formula = originalFormula;
                    }
                    else
                    {
                        cell.PutValue(originalValue);
                    }
                }
            }

            // Unmerge the range; each cell now retains the formula/value.
            mergedRange.UnMerge();

            // Recalculate formulas to update dependent cells.
            workbook.CalculateFormula();

            // Save the modified workbook.
            workbook.Save(outputPath);
            Console.WriteLine($"Successfully unmerged range {startCell}:{endCell} and retained formulas.");
            Console.WriteLine($"Result saved to {outputPath}");
        }
        catch (Exception ex)
        {
            // Report any errors that occur during processing.
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
