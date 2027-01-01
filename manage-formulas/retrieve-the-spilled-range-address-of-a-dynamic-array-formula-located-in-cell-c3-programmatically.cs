// Title: How to programmatically retrieve the spill range address of a dynamic array formula in cell C3 using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# get spill range of a dynamic array formula in a specific cell | how to retrieve spilled range address for cell C3 using Aspose.Cells | C# refresh dynamic array formulas and obtain spill area with Aspose.Cells | using reflection to call GetSpillRange when not directly exposed in Aspose.Cells | convert CellArea object to A1 style address in Aspose.Cells .NET
// Tags: Aspose.Cells GetSpillRange method | dynamic array spill area extraction C# | refresh dynamic array formulas programmatically | CellArea to A1 address conversion C# | reflection invoke Aspose.Cells Cell method

using System;
using System.IO;
using System.Reflection;
using Aspose.Cells;

// The example loads an Excel workbook, verifies that cell C3 contains a formula, refreshes dynamic array formulas, uses reflection to invoke the hidden Cell.GetSpillRange method, converts the resulting CellArea to an A1‑style address, and outputs the spill range for the dynamic array formula.
class Program
{
    static void Main(string[] args)
    {
        const string inputPath = "input.xlsx";

        // Verify that the input file exists before attempting to load it
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Input file \"{inputPath}\" not found.");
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

        Worksheet worksheet = workbook.Worksheets[0];
        const string formulaCellAddress = "C3";

        Cell formulaCell;
        try
        {
            formulaCell = worksheet.Cells[formulaCellAddress];
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error accessing cell {formulaCellAddress}: {ex.Message}");
            return;
        }

        if (!formulaCell.IsFormula)
        {
            Console.WriteLine($"Cell {formulaCellAddress} does not contain a formula.");
            return;
        }

        // Refresh dynamic array formulas so the spill range is up‑to‑date
        try
        {
            workbook.RefreshDynamicArrayFormulas(true);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error while refreshing dynamic array formulas: {ex.Message}");
            return;
        }

        // Retrieve the spill range (if any) using reflection to stay compatible with older versions
        CellArea? spillRange = null;
        try
        {
            MethodInfo getSpillRangeMethod = typeof(Cell).GetMethod("GetSpillRange", Type.EmptyTypes);
            if (getSpillRangeMethod != null)
            {
                object result = getSpillRangeMethod.Invoke(formulaCell, null);
                if (result != null)
                {
                    spillRange = (CellArea)result;
                }
            }
            else
            {
                Console.WriteLine("GetSpillRange method is not available in this Aspose.Cells version.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error retrieving spill range: {ex.Message}");
        }

        if (spillRange == null)
        {
            Console.WriteLine($"Cell {formulaCellAddress} does not have a spill range (it may not be a dynamic array formula).");
            return;
        }

        // Convert the CellArea to a readable address string (e.g., "C3:E5")
        string startAddress = GetCellAddress(spillRange.Value.StartRow, spillRange.Value.StartColumn);
        string endAddress   = GetCellAddress(spillRange.Value.EndRow,   spillRange.Value.EndColumn);
        string spillAddress = $"{startAddress}:{endAddress}";

        Console.WriteLine($"Dynamic array formula in {formulaCellAddress} spills to range: {spillAddress}");
    }

    // Helper to convert zero‑based row/column indexes to an A1 style address
    private static string GetCellAddress(int rowIndex, int columnIndex)
    {
        return $"{ColumnIndexToName(columnIndex)}{rowIndex + 1}";
    }

    // Converts a zero‑based column index to its Excel column name (e.g., 0 -> "A")
    private static string ColumnIndexToName(int columnIndex)
    {
        const string letters = "ABCDEFGHIJKLMNOPQRSTUVWXYZ";
        string name = string.Empty;
        int dividend = columnIndex + 1;

        while (dividend > 0)
        {
            int modulo = (dividend - 1) % 26;
            name = letters[modulo] + name;
            dividend = (dividend - modulo) / 26;
        }

        return name;
    }
}
