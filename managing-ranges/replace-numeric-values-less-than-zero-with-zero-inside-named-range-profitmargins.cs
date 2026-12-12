// Title: Replace negative values with zero in the "ProfitMargins" named range using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set negative numbers to zero in a specific named range | How to iterate over cells of a named range and modify values with Aspose.Cells | C# code to sanitize Excel data by converting values less than 0 to 0 in a named range | Using Aspose.Cells to update numeric cells in an Excel workbook named range | Replace negative profit margin values in Excel using Aspose.Cells .NET API
// Tags: replace negative numbers Aspose.Cells | named range iteration C# | set cell value to zero Aspose.Cells | Excel numeric cell sanitization .NET | process ProfitMargins range Aspose

using System;
using System.IO;
using Aspose.Cells;

// The example loads an Excel workbook, retrieves the named range "ProfitMargins", iterates through each cell, and replaces any numeric value that is less than zero with zero. The modified workbook is then saved, with error handling for missing files or missing named ranges.
class Program
{
    static void Main(string[] args)
    {
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";
        const string namedRange = "ProfitMargins";

        try
        {
            // Verify that the input file exists to avoid FileNotFoundException.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found.");
                return;
            }

            // Load the workbook.
            Workbook workbook = new Workbook(inputPath);

            // Retrieve the named range. Use GetRangeByName which returns an Aspose.Cells.Range.
            Aspose.Cells.Range profitRange = workbook.Worksheets.GetRangeByName(namedRange);

            if (profitRange == null)
            {
                Console.WriteLine($"Named range \"{namedRange}\" was not found in the workbook.");
                return;
            }

            // Iterate through each cell in the range.
            for (int row = 0; row < profitRange.RowCount; row++)
            {
                for (int col = 0; col < profitRange.ColumnCount; col++)
                {
                    Cell cell = profitRange[row, col];
                    if (cell == null)
                        continue;

                    // Process only numeric cells.
                    if (cell.Type == CellValueType.IsNumeric)
                    {
                        double value = cell.DoubleValue;
                        if (value < 0)
                        {
                            // Replace negative value with zero.
                            cell.PutValue(0);
                        }
                    }
                }
            }

            // Save the modified workbook.
            workbook.Save(outputPath);
            Console.WriteLine($"Processing complete. Modified file saved as \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
