using System;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Determine the workbook file path.
        string workbookPath = args.Length > 0 ? args[0] : "largeWorkbook.xlsx";

        // Verify that the workbook file exists before attempting to load it.
        if (!File.Exists(workbookPath))
        {
            Console.WriteLine($"Error: The file \"{workbookPath}\" does not exist.");
            return;
        }

        try
        {
            // Start measuring time.
            Stopwatch timer = Stopwatch.StartNew();

            // Load the workbook.
            Workbook workbook = new Workbook(workbookPath);

            long initializedCellCount = 0;

            // Iterate through each worksheet.
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // The Cells collection enumerates only initialized (non‑empty) cells,
                // so each cell encountered contributes to the count.
                foreach (Cell cell in sheet.Cells)
                {
                    initializedCellCount++;
                }
            }

            // Stop the timer.
            timer.Stop();

            // Output the results.
            Console.WriteLine($"Workbook: {Path.GetFileName(workbookPath)}");
            Console.WriteLine($"Total initialized cells across all worksheets: {initializedCellCount}");
            Console.WriteLine($"Time taken to enumerate: {timer.Elapsed}");
        }
        catch (Exception ex)
        {
            // Log any unexpected errors.
            Console.WriteLine($"An exception occurred: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
    }
}