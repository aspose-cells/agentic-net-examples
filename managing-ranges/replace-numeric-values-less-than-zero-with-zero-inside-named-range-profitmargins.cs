// Title: Replace negative numeric values with zero in the "ProfitMargins" named range using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells set negative values to zero in a specific named range | How to iterate over a named range and replace values less than 0 with 0 using Aspose.Cells | Aspose.Cells .NET replace negative numbers in Excel named range ProfitMargins | Update numeric cells to zero when they are negative in an Aspose.Cells workbook | Sanitize negative profit margins in Excel with C# and Aspose.Cells
// Tags: Aspose.Cells named range value replacement | C# set negative Excel cells to zero | numeric cell correction Aspose.Cells | ProfitMargins range update Aspose.Cells | Excel workbook sanitization using Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example loads an Excel file, retrieves the "ProfitMargins" named range, iterates through each cell, checks for numeric values, replaces any value less than zero with zero, and saves the modified workbook.
class Program
{
    static void Main(string[] args)
    {
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";
        const string namedRange = "ProfitMargins";

        // Ensure the input file exists.
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Input file \"{inputPath}\" not found.");
            return;
        }

        // Load the workbook.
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

        // Retrieve the named range.
        Aspose.Cells.Range profitRange = workbook.Worksheets.GetRangeByName(namedRange);
        if (profitRange == null)
        {
            Console.WriteLine($"Named range \"{namedRange}\" was not found in the workbook.");
            return;
        }

        // Replace negative numeric values with zero.
        int rows = profitRange.RowCount;
        int cols = profitRange.ColumnCount;

        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < cols; c++)
            {
                Cell cell = profitRange[r, c];
                if (cell == null || cell.Value == null)
                    continue;

                double? numeric = null;
                if (cell.Value is double d) numeric = d;
                else if (cell.Value is int i) numeric = i;
                else if (cell.Value is decimal dec) numeric = (double)dec;
                else if (cell.Value is float f) numeric = f;
                else if (cell.Value is long l) numeric = l;

                if (numeric.HasValue && numeric.Value < 0)
                {
                    cell.PutValue(0);
                }
            }
        }

        // Save the modified workbook.
        try
        {
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }
}
