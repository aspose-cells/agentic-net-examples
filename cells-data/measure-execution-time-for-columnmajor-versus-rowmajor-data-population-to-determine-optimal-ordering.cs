using System;
using System.Diagnostics;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Define the size of the data set.
        // Adjust these numbers if you run into memory limits.
        const int rowCount = 2000;
        const int columnCount = 2000;

        // -------------------------------------------------
        // Row‑major population (rows first, then columns)
        // -------------------------------------------------
        Workbook rowMajorWorkbook = new Workbook();
        Worksheet rowMajorSheet = rowMajorWorkbook.Worksheets[0];

        Stopwatch rowTimer = Stopwatch.StartNew();

        for (int row = 0; row < rowCount; row++)
        {
            for (int col = 0; col < columnCount; col++)
            {
                // Put a simple numeric value; any object is acceptable.
                rowMajorSheet.Cells[row, col].PutValue(row * columnCount + col);
            }
        }

        rowTimer.Stop();
        Console.WriteLine($"Row‑major population elapsed: {rowTimer.ElapsedMilliseconds} ms");

        // Save the result so you can verify the data if needed.
        rowMajorWorkbook.Save("RowMajorPopulation.xlsx");

        // -------------------------------------------------
        // Column‑major population (columns first, then rows)
        // -------------------------------------------------
        Workbook columnMajorWorkbook = new Workbook();
        Worksheet columnMajorSheet = columnMajorWorkbook.Worksheets[0];

        Stopwatch columnTimer = Stopwatch.StartNew();

        for (int col = 0; col < columnCount; col++)
        {
            for (int row = 0; row < rowCount; row++)
            {
                columnMajorSheet.Cells[row, col].PutValue(row * columnCount + col);
            }
        }

        columnTimer.Stop();
        Console.WriteLine($"Column‑major population elapsed: {columnTimer.ElapsedMilliseconds} ms");

        // Save the result.
        columnMajorWorkbook.Save("ColumnMajorPopulation.xlsx");
    }
}