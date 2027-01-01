using System;
using System.Diagnostics;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Define the size of the data range
        int rows = 1000;
        int cols = 1000;

        // Create a new workbook
        Workbook workbook = new Workbook();

        // Add worksheets for each population method
        Worksheet columnMajorSheet = workbook.Worksheets[workbook.Worksheets.Add()];
        columnMajorSheet.Name = "ColumnMajor";

        Worksheet rowMajorSheet = workbook.Worksheets[workbook.Worksheets.Add()];
        rowMajorSheet.Name = "RowMajor";

        // Measure column‑major data population
        Stopwatch sw = new Stopwatch();
        sw.Start();
        for (int col = 0; col < cols; col++)
        {
            for (int row = 0; row < rows; row++)
            {
                // Populate cell with a sample value
                columnMajorSheet.Cells[row, col].PutValue(row * cols + col);
            }
        }
        sw.Stop();
        Console.WriteLine($"Column‑major population time: {sw.ElapsedMilliseconds} ms");

        // Measure row‑major data population
        sw.Reset();
        sw.Start();
        for (int row = 0; row < rows; row++)
        {
            for (int col = 0; col < cols; col++)
            {
                // Populate cell with the same sample value
                rowMajorSheet.Cells[row, col].PutValue(row * cols + col);
            }
        }
        sw.Stop();
        Console.WriteLine($"Row‑major population time: {sw.ElapsedMilliseconds} ms");

        // Save the workbook (optional, for verification)
        workbook.Save("PopulationTiming.xlsx");
    }
}