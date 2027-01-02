using System;
using System.IO;
using Aspose.Cells;

namespace MaxDisplayRangeCounter
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input workbook. Change as needed.
            string inputPath = "input.xlsx";

            Workbook workbook = null;

            // Try to load the workbook; if it fails or the file does not exist, create a sample workbook.
            try
            {
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    throw new FileNotFoundException($"File \"{inputPath}\" not found.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                Console.WriteLine("Creating a sample workbook with some data...");

                try
                {
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    Cells cells = ws.Cells;

                    // Populate sample data
                    cells["A1"].PutValue("Header");
                    cells["B1"].PutValue("Value");
                    cells["A2"].PutValue("Item 1");
                    cells["B2"].PutValue(123);
                    cells["A3"].PutValue("Item 2");
                    cells["B3"].PutValue(456);
                    cells["C5"].PutValue("Extra");

                    // Save the sample workbook for future runs
                    workbook.Save(inputPath);
                    Console.WriteLine($"Sample workbook saved to \"{inputPath}\".");
                }
                catch (Exception innerEx)
                {
                    Console.WriteLine($"Error creating sample workbook: {innerEx.Message}");
                    return;
                }
            }

            // Work with the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cellsCollection = worksheet.Cells;

            // Obtain the maximum display range (the smallest rectangle that contains all displayed cells)
            Aspose.Cells.Range maxRange = cellsCollection.MaxDisplayRange;

            // If the worksheet is completely empty, treat the range as empty.
            if (maxRange.RowCount == 0 || maxRange.ColumnCount == 0)
            {
                Console.WriteLine("The worksheet contains no displayed cells.");
                return;
            }

            // Determine start/end rows and columns from the Range object
            int startRow = maxRange.FirstRow;
            int endRow = maxRange.FirstRow + maxRange.RowCount - 1;
            int startColumn = maxRange.FirstColumn;
            int endColumn = maxRange.FirstColumn + maxRange.ColumnCount - 1;

            int nonEmptyCount = 0;

            // Iterate through each cell in the maximum display range
            for (int row = startRow; row <= endRow; row++)
            {
                for (int col = startColumn; col <= endColumn; col++)
                {
                    try
                    {
                        Cell cell = cellsCollection[row, col];

                        // Count cells that are not empty (contain a value, formula, or style)
                        // A cell is considered non‑empty if its Value is not null.
                        if (cell != null && cell.Value != null)
                        {
                            nonEmptyCount++;
                        }
                    }
                    catch (Exception cellEx)
                    {
                        Console.WriteLine($"Error processing cell [{row}, {col}]: {cellEx.Message}");
                    }
                }
            }

            Console.WriteLine($"Maximum display range: Rows {startRow}-{endRow}, Columns {startColumn}-{endColumn}");
            Console.WriteLine($"Number of non‑empty cells in the maximum display range: {nonEmptyCount}");
        }
    }
}