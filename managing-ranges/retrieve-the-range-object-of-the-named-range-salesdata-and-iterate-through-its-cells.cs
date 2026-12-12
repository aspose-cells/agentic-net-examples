// Title: Retrieve the "SalesData" named range and iterate its cells using Aspose.Cells for .NET (C#)
// Common Searches: aspnet c# how to get a named range from an Excel workbook using Aspose.Cells | example code to loop through all cells of a named range with Aspose.Cells | access cells by relative row and column indices inside a named range in Aspose.Cells | read values and formulas from a named range "SalesData" using Aspose.Cells C# | debug missing named range error Aspose.Cells GetRangeByName
// Tags: retrieve named range Aspose.Cells C# | iterate cells in named range Aspose.Cells | relative index access range cells Aspose.Cells | read named range values and formulas Aspose.Cells | GetRangeByName usage Aspose.Cells example

using System;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace AsposeCellsNamedRangeDemo
{
    // The sample loads an Excel workbook, obtains the named range "SalesData" via Workbook.Worksheets.GetRangeByName, prints its worksheet, address, and dimensions, iterates each Cell to display its address and value (or formula), and then shows how to access cells using the range's row‑column indexer.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine workbook path (argument or default)
            string workbookPath = args.Length > 0 ? args[0] : "input.xlsx";

            // Verify file existence to avoid FileNotFoundException
            if (!File.Exists(workbookPath))
            {
                Console.Error.WriteLine($"Error: Workbook file \"{workbookPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);

                // Retrieve the named range "SalesData"
                AsposeRange salesRange = workbook.Worksheets.GetRangeByName("SalesData");

                if (salesRange == null)
                {
                    Console.Error.WriteLine("Error: Named range \"SalesData\" was not found in the workbook.");
                    return;
                }

                // Output basic range information
                Console.WriteLine($"Named range \"SalesData\" located on worksheet \"{salesRange.Worksheet.Name}\".");
                Console.WriteLine($"Address: {salesRange.RefersTo}");
                Console.WriteLine($"First row index: {salesRange.FirstRow}, First column index: {salesRange.FirstColumn}");
                Console.WriteLine($"Row count: {salesRange.RowCount}, Column count: {salesRange.ColumnCount}");
                Console.WriteLine();

                // Iterate through each cell in the range
                foreach (Cell cell in salesRange)
                {
                    string address = cell.Name;
                    string value = cell.IsFormula ? $"Formula={cell.Formula}" : cell.StringValue;
                    Console.WriteLine($"{address}: {value}");
                }

                // Demonstrate accessing cells via relative indices
                Console.WriteLine();
                Console.WriteLine("Accessing cells by relative indices within the range:");
                for (int r = 0; r < salesRange.RowCount; r++)
                {
                    for (int c = 0; c < salesRange.ColumnCount; c++)
                    {
                        Cell relativeCell = salesRange[r, c];
                        Console.Write($"{relativeCell.StringValue}\t");
                    }
                    Console.WriteLine();
                }
            }
            catch (Exception ex)
            {
                // Report unexpected exceptions
                Console.Error.WriteLine($"Unhandled exception: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
