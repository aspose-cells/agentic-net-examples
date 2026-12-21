// Title: Benchmarking Aspose.Cells RemoveUnusedStyles method across different workbook sizes in C#
// Common Searches: how to measure performance of RemoveUnusedStyles in Aspose.Cells C# | benchmarking style cleanup time for large Excel files using Aspose.Cells .NET | Aspose.Cells RemoveUnusedStyles scaling test with varying row counts | C# code to profile RemoveUnusedStyles execution time in Excel workbooks | evaluate impact of unused style removal on file size with Aspose.Cells
// Tags: Aspose.Cells RemoveUnusedStyles performance test | C# Excel style pool reduction benchmark | unused style cleanup impact on workbook size | scaling analysis of style removal by row count | measure execution time of Aspose.Cells style cleanup

using System;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;

// The sample creates temporary Excel workbooks of various row counts, assigns a unique style to each cell, deletes a portion of rows to generate unused styles, records the style pool size before and after calling wb.RemoveUnusedStyles, measures the cleanup duration with a Stopwatch, saves both original and cleaned files, and outputs rows, columns, style counts, removed styles, elapsed milliseconds, and file sizes.
class Program
{
    static void Main()
    {
        // Ensure Aspose.Cells license is set if you have one.
        // License license = new License();
        // license.SetLicense("Aspose.Cells.lic");

        // Define workbook sizes (number of rows) to test.
        int[] rowCounts = new int[] { 100, 500, 1000, 2000, 5000 };
        int columns = 10; // Fixed number of columns for all tests.

        Console.WriteLine("Benchmark: RemoveUnusedStyles scaling behavior");
        Console.WriteLine($"Columns per sheet: {columns}");
        Console.WriteLine();

        foreach (int rows in rowCounts)
        {
            BenchmarkRemoveUnusedStyles(rows, columns);
        }

        Console.WriteLine("Benchmark completed.");
    }

    private static void BenchmarkRemoveUnusedStyles(int totalRows, int totalColumns)
    {
        // Create a temporary folder for workbook files.
        string tempFolder = Path.Combine(Path.GetTempPath(), "AsposeCellsBenchmark");
        Directory.CreateDirectory(tempFolder);

        string filePath = Path.Combine(tempFolder, $"Benchmark_{totalRows}x{totalColumns}.xlsx");

        // 1. Build workbook with many distinct styles.
        using (Workbook wb = new Workbook())
        {
            Worksheet ws = wb.Worksheets[0];

            // Populate cells and assign a unique style to each cell.
            for (int r = 0; r < totalRows; r++)
            {
                for (int c = 0; c < totalColumns; c++)
                {
                    Cell cell = ws.Cells[r, c];
                    cell.PutValue($"R{r}C{c}");

                    // Create a style that varies by row index to generate many styles.
                    Style style = wb.CreateStyle();
                    style.Font.Name = "Arial";
                    style.Font.Size = 10 + (r % 5);
                    style.Font.IsBold = (r % 2 == 0);
                    style.ForegroundColor = System.Drawing.Color.FromArgb(200, (r * 3) % 256, (c * 5) % 256);
                    style.Pattern = BackgroundType.Solid;

                    cell.SetStyle(style);
                }
            }

            // Save the workbook before removal (optional, helps verify file creation).
            wb.Save(filePath, SaveFormat.Xlsx);

            // 2. Delete a portion of rows to create unused styles.
            // Delete the last 30% of rows; their styles become unused.
            int rowsToDelete = (int)(totalRows * 0.3);
            ws.Cells.DeleteRows(totalRows - rowsToDelete, rowsToDelete);

            // Capture style count before cleanup.
            int stylesBefore = wb.CountOfStylesInPool;

            // 3. Measure RemoveUnusedStyles execution time.
            Stopwatch sw = Stopwatch.StartNew();
            wb.RemoveUnusedStyles();
            sw.Stop();

            // Capture style count after cleanup.
            int stylesAfter = wb.CountOfStylesInPool;

            // Save the cleaned workbook (optional).
            string cleanedPath = Path.Combine(tempFolder, $"Benchmark_Cleaned_{totalRows}x{totalColumns}.xlsx");
            wb.Save(cleanedPath, SaveFormat.Xlsx);

            // Output results.
            Console.WriteLine($"Rows: {totalRows}, Columns: {totalColumns}");
            Console.WriteLine($"  Styles before cleanup : {stylesBefore}");
            Console.WriteLine($"  Styles after cleanup  : {stylesAfter}");
            Console.WriteLine($"  Removed unused styles : {stylesBefore - stylesAfter}");
            Console.WriteLine($"  RemoveUnusedStyles time: {sw.ElapsedMilliseconds} ms");
            Console.WriteLine($"  Original file size: {new FileInfo(filePath).Length / 1024} KB");
            Console.WriteLine($"  Cleaned file size : {new FileInfo(cleanedPath).Length / 1024} KB");
            Console.WriteLine();
        }

        // Clean up temporary files (optional – comment out if you need to inspect them).
        try
        {
            File.Delete(filePath);
            File.Delete(Path.Combine(tempFolder, $"Benchmark_Cleaned_{totalRows}x{totalColumns}.xlsx"));
        }
        catch
        {
            // Ignored – files may be in use if an exception occurred earlier.
        }
    }
}
