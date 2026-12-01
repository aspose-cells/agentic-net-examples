// Title: Identify and list all cells containing #DIV/0! formula errors in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# code to locate #DIV/0! errors in an Excel workbook with Aspose.Cells | Aspose.Cells iterate used range to collect formula error cells | How to get addresses of cells that return #DIV/0! after calculation in .NET | Retrieve list of division by zero error cells from Excel using Aspose.Cells | Identify and count #DIV/0! cells in all worksheets with Aspose.Cells C#
// Tags: Aspose.Cells locate division by zero error cells | C# enumerate Excel formula error cells using Aspose | scan used range for #DIV/0! errors Aspose.Cells | list cell addresses of formula errors in .NET | collect error cells from workbook with Aspose.Cells

using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace AsposeCellsDivZeroFinder
{
    // The example loads an Excel file with Aspose.Cells, forces formula calculation, scans each worksheet's used range, checks each cell for the IsError type with a StringValue of "#DIV/0!", gathers those cells into a list, and outputs the total count along with worksheet names and cell addresses.
    class Program
    {
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: AsposeCellsDivZeroFinder <input‑excel‑file>");
                return;
            }

            string inputPath = args[0];

            try
            {
                // Load the workbook from the supplied file.
                Workbook workbook = new Workbook(inputPath);

                // Ensure all formulas are evaluated so that error values are materialised.
                workbook.CalculateFormula();

                // Collection that will hold cells containing the #DIV/0! error.
                List<Cell> divZeroCells = new List<Cell>();

                // Iterate through each worksheet.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;

                    // Determine the used range to avoid scanning the entire sheet.
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];

                            // A cell that results in an error has the type IsError.
                            // The string representation of the error is stored in StringValue.
                            if (cell.Type == CellValueType.IsError && cell.StringValue == "#DIV/0!")
                            {
                                divZeroCells.Add(cell);
                            }
                        }
                    }
                }

                // Output the results.
                Console.WriteLine($"Total cells with #DIV/0! error: {divZeroCells.Count}");
                foreach (Cell errCell in divZeroCells)
                {
                    // The cell's Name property gives the address (e.g., "B5").
                    Console.WriteLine($"Worksheet: \"{errCell.Worksheet.Name}\", Cell: {errCell.Name}");
                }

                // Optionally, you could save the workbook after processing.
                // workbook.Save("Processed_" + System.IO.Path.GetFileName(inputPath));
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the file: {ex.Message}");
            }
        }
    }
}
