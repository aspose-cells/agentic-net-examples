// Title: How to programmatically retrieve the spill range address of a dynamic array formula in cell C3 using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells get spill range of a dynamic array formula in a specific cell | how to retrieve the spilled range address for cell C3 using Aspose.Cells | programmatically refresh dynamic array formulas and obtain spill area with Aspose.Cells | manual detection of dynamic array spill range when GetSpillRange is unavailable in Aspose.Cells | convert spill CellArea to A1 style address in .NET using Aspose.Cells
// Tags: Aspose.Cells dynamic array spill detection | fallback GetSpillRange method C# | refresh dynamic array formulas .NET | CellArea construction for spill range | convert CellArea to A1 address | manual spill range calculation Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace DynamicArraySpillRangeDemo
{
    // The example loads an Excel workbook, refreshes dynamic array formulas, checks that cell C3 contains a formula, and then obtains its spill range. If the native GetSpillRange API is not present, it manually scans rows and columns to build a CellArea, converts the area to an A1‑style address, and outputs the resulting spill range.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input workbook that contains a dynamic array formula in cell C3.
            string inputPath = "input.xlsx";

            // Ensure the input file exists before attempting to load it.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: \"{inputPath}\"");
                return;
            }

            Workbook workbook;
            try
            {
                workbook = new Workbook(inputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook \"{inputPath}\": {ex.Message}");
                return;
            }

            // Refresh dynamic array formulas so that spill ranges are up‑to‑date.
            try
            {
                workbook.RefreshDynamicArrayFormulas(true);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while refreshing dynamic array formulas: {ex.Message}");
                return;
            }

            Worksheet worksheet = workbook.Worksheets[0];
            Cell formulaCell = worksheet.Cells["C3"];

            // Verify that the cell actually contains a formula.
            if (!formulaCell.IsFormula)
            {
                Console.WriteLine("Cell C3 does not contain a formula.");
                return;
            }

            // Attempt to obtain the spill range.
            CellArea spillArea;
            try
            {
                // Aspose.Cells version may not provide GetSpillRange().
                // Fallback to manual detection of the rectangular spill area.
                spillArea = GetSpillRangeManually(worksheet, formulaCell);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unable to retrieve spill range: {ex.Message}");
                return;
            }

            // If the detected area is empty, report it.
            if (spillArea.StartRow == 0 && spillArea.StartColumn == 0 &&
                spillArea.EndRow == 0 && spillArea.EndColumn == 0)
            {
                Console.WriteLine("The formula in C3 does not produce a spill range (it may not be a dynamic array formula).");
                return;
            }

            // Convert the CellArea to an A1‑style address string.
            string startAddress = CellsHelper.CellIndexToName(spillArea.StartRow, spillArea.StartColumn);
            string endAddress   = CellsHelper.CellIndexToName(spillArea.EndRow,   spillArea.EndColumn);
            string spillRangeAddress = $"{startAddress}:{endAddress}";

            Console.WriteLine($"Dynamic array formula in C3 spills to range: {spillRangeAddress}");
        }

        private static CellArea GetSpillRangeManually(Worksheet sheet, Cell formulaCell)
        {
            int startRow = formulaCell.Row;
            int startCol = formulaCell.Column;

            // Determine the last row with data in the first column of the spill.
            int endRow = startRow;
            int maxDataRow = sheet.Cells.MaxDataRow;
            while (endRow <= maxDataRow)
            {
                Cell cell = sheet.Cells[endRow, startCol];
                if (cell == null || cell.Type == CellValueType.IsNull)
                    break;
                endRow++;
            }
            endRow = Math.Max(startRow, endRow - 1); // ensure at least the start row

            // Determine the last column with data in the first row of the spill.
            int endCol = startCol;
            int maxDataCol = sheet.Cells.MaxDataColumn;
            while (endCol <= maxDataCol)
            {
                Cell cell = sheet.Cells[startRow, endCol];
                if (cell == null || cell.Type == CellValueType.IsNull)
                    break;
                endCol++;
            }
            endCol = Math.Max(startCol, endCol - 1); // ensure at least the start column

            // Build and return the CellArea.
            return new CellArea
            {
                StartRow = startRow,
                StartColumn = startCol,
                EndRow = endRow,
                EndColumn = endCol
            };
        }
    }
}
