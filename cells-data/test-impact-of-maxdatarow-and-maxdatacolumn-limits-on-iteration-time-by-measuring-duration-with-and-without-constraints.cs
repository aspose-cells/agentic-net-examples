using System;
using System.Diagnostics;
using Aspose.Cells;

class MaxDataRowColumnPerformanceTest
{
    static void Main()
    {
        // Define the size of the data set
        const int totalRows = 20000;   // total rows to fill
        const int totalCols = 200;     // total columns to fill

        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];
        Cells cells = sheet.Cells;

        // Fill the worksheet with sample data
        for (int i = 0; i < totalRows; i++)
        {
            for (int j = 0; j < totalCols; j++)
            {
                // Store a simple integer value
                cells[i, j].PutValue(i * totalCols + j);
            }
        }

        // Ensure the data is committed (optional, forces calculation)
        workbook.CalculateFormula();

        // Measure iteration time using MaxDataRow and MaxDataColumn limits
        Stopwatch swWithLimits = Stopwatch.StartNew();
        int maxRow = cells.MaxDataRow;       // last row that contains data
        int maxCol = cells.MaxDataColumn;    // last column that contains data

        for (int i = 0; i <= maxRow; i++)
        {
            for (int j = 0; j <= maxCol; j++)
            {
                // Access the cell value (read-only operation)
                var value = cells[i, j].Value;
            }
        }
        swWithLimits.Stop();

        // Measure iteration time without using limits (full range)
        Stopwatch swWithoutLimits = Stopwatch.StartNew();

        for (int i = 0; i < totalRows; i++)
        {
            for (int j = 0; j < totalCols; j++)
            {
                // Access the cell value (read-only operation)
                var value = cells[i, j].Value;
            }
        }
        swWithoutLimits.Stop();

        // Output the measured durations
        Console.WriteLine($"Iteration with MaxDataRow/MaxDataColumn limits: {swWithLimits.ElapsedMilliseconds} ms");
        Console.WriteLine($"Iteration without limits (full range): {swWithoutLimits.ElapsedMilliseconds} ms");
    }
}