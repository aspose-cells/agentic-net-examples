// Title: How to count total, empty and filled cells in each worksheet of an Excel file using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells count empty cells in a worksheet | Get number of filled cells per sheet with Aspose.Cells .NET | Enumerate all cells and calculate empty vs non‑empty cells using Aspose.Cells | Determine total cells in used range of an Excel worksheet with Aspose.Cells | Handle completely empty worksheets when counting cells in Aspose.Cells
// Tags: count empty cells Aspose.Cells C# | enumerate worksheet cells using MaxDataRow MaxDataColumn | calculate filled cell count Aspose.Cells .NET | process empty worksheets Aspose.Cells | cell type detection CellValueType.IsNull Aspose.Cells | total cells per sheet Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsCellSummary
{
    // The example loads an Excel workbook, iterates through every worksheet, obtains the used range via MaxDataRow and MaxDataColumn, and walks each cell in that range. It counts total cells, treats cells with CellValueType.IsNull as empty, and all others as filled, then prints the totals per sheet while correctly handling completely empty worksheets and reporting errors.
    class Program
    {
        /// <param name="args">
        /// args[0] (optional) – full path to the Excel file to process.
        /// If omitted, the program looks for "input.xlsx" in the current directory.
        /// </param>
        static void Main(string[] args)
        {
            // Determine the workbook file path
            string workbookPath = args.Length > 0
                ? args[0]
                : Path.Combine(Directory.GetCurrentDirectory(), "input.xlsx");

            if (!File.Exists(workbookPath))
            {
                Console.Error.WriteLine($"Error: The file \"{workbookPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    try
                    {
                        // Get the used range (max data row/column). This includes cells that contain data.
                        int maxRow = sheet.Cells.MaxDataRow;          // zero‑based index of the last row that contains data
                        int maxColumn = sheet.Cells.MaxDataColumn;    // zero‑based index of the last column that contains data

                        // If the sheet is completely empty MaxDataRow/MaxDataColumn return -1.
                        // In that case we treat the sheet as having zero cells.
                        if (maxRow < 0 || maxColumn < 0)
                        {
                            Console.WriteLine($"Worksheet \"{sheet.Name}\":");
                            Console.WriteLine("  Total cells: 0");
                            Console.WriteLine("  Filled cells: 0");
                            Console.WriteLine("  Empty cells: 0");
                            Console.WriteLine();
                            continue;
                        }

                        long totalCells = (long)(maxRow + 1) * (maxColumn + 1);
                        long filledCells = 0;
                        long emptyCells = 0;

                        // Enumerate each cell in the defined range
                        for (int row = 0; row <= maxRow; row++)
                        {
                            for (int col = 0; col <= maxColumn; col++)
                            {
                                Cell cell = sheet.Cells[row, col];

                                // Determine emptiness by checking the cell type.
                                if (cell.Type == CellValueType.IsNull)
                                {
                                    emptyCells++;
                                }
                                else
                                {
                                    filledCells++;
                                }
                            }
                        }

                        // Output the summary for the current worksheet
                        Console.WriteLine($"Worksheet \"{sheet.Name}\":");
                        Console.WriteLine($"  Total cells : {totalCells}");
                        Console.WriteLine($"  Filled cells: {filledCells}");
                        Console.WriteLine($"  Empty cells : {emptyCells}");
                        Console.WriteLine();
                    }
                    catch (Exception sheetEx)
                    {
                        Console.Error.WriteLine($"Error processing worksheet \"{sheet.Name}\": {sheetEx.Message}");
                    }
                }
            }
            catch (Exception ex)
            {
                // Catch any unexpected errors and display them
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
