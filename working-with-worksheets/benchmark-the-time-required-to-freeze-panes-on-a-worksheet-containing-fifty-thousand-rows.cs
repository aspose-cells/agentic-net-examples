using System;
using System.Diagnostics;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet worksheet = workbook.Worksheets[0];
        Cells cells = worksheet.Cells;

        // Populate the worksheet with 50,000 rows of sample data
        for (int i = 0; i < 50000; i++)
        {
            cells[i, 0].PutValue($"Row {i + 1}");
            cells[i, 1].PutValue(i);
        }

        // Define freeze pane parameters
        // Freeze the top 5 rows and the left 2 columns
        int freezeRow = 5;          // Row index where the split occurs (0‑based)
        int freezeColumn = 2;       // Column index where the split occurs (0‑based)
        int frozenRows = 5;         // Number of rows to freeze
        int frozenColumns = 2;      // Number of columns to freeze

        // Benchmark the FreezePanes operation
        Stopwatch stopwatch = Stopwatch.StartNew();
        worksheet.FreezePanes(freezeRow, freezeColumn, frozenRows, frozenColumns);
        stopwatch.Stop();

        Console.WriteLine($"FreezePanes execution time: {stopwatch.Elapsed.TotalMilliseconds} ms");

        // Save the workbook to verify that the operation succeeded
        workbook.Save("FreezePanesBenchmark.xlsx", SaveFormat.Xlsx);
    }
}