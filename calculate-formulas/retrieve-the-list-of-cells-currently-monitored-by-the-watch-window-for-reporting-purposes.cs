using System;
using System.Collections;
using Aspose.Cells;

namespace WatchWindowReporter
{
    class Program
    {
        /// <summary>
        /// Entry point of the console application.
        /// Usage:
        ///   WatchWindowReporter.exe [path-to-workbook]
        /// If no path is supplied, a temporary workbook with a sample watch is created.
        /// </summary>
        static void Main(string[] args)
        {
            string workbookPath = null;
            if (args.Length > 0)
            {
                workbookPath = args[0];
            }

            try
            {
                Workbook workbook;
                if (!string.IsNullOrEmpty(workbookPath))
                {
                    // Load the workbook from the specified file.
                    workbook = new Workbook(workbookPath);
                }
                else
                {
                    // Create a sample workbook and add a watch for demonstration.
                    workbook = CreateSampleWorkbookWithWatch();
                    Console.WriteLine("No workbook path supplied. A sample workbook with a watch has been created in memory.");
                }

                // Iterate through all worksheets and list their watched cells.
                for (int sheetIndex = 0; sheetIndex < workbook.Worksheets.Count; sheetIndex++)
                {
                    Worksheet sheet = workbook.Worksheets[sheetIndex];
                    CellWatchCollection watches = sheet.CellWatches;

                    Console.WriteLine($"Worksheet [{sheetIndex}] \"{sheet.Name}\" - Watched Cells:");

                    if (watches.Count == 0)
                    {
                        Console.WriteLine("  (none)");
                        continue;
                    }

                    for (int i = 0; i < watches.Count; i++)
                    {
                        CellWatch watch = watches[i];
                        // CellWatch provides CellName, Row, Column properties.
                        Console.WriteLine($"  Watch #{i}: CellName = {watch.CellName}, Row = {watch.Row}, Column = {watch.Column}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a new workbook, adds some data, and registers a cell watch.
        /// The workbook is kept in memory; it is not saved to disk.
        /// </summary>
        /// <returns>A Workbook instance containing a single watched cell.</returns>
        private static Workbook CreateSampleWorkbookWithWatch()
        {
            // Initialize a new workbook.
            Workbook wb = new Workbook();

            // Access the first worksheet.
            Worksheet ws = wb.Worksheets[0];
            ws.Name = "SampleSheet";

            // Populate a few cells with sample data.
            ws.Cells["A1"].PutValue("Product");
            ws.Cells["B1"].PutValue("Price");
            ws.Cells["A2"].PutValue("Apple");
            ws.Cells["B2"].PutValue(2.5);
            ws.Cells["A3"].PutValue("Banana");
            ws.Cells["B3"].PutValue(1.8);

            // Add a watch on cell B2 (price of Apple).
            int watchIndex = ws.CellWatches.Add("B2");
            // Optionally retrieve the watch to confirm.
            CellWatch cw = ws.CellWatches[watchIndex];
            // No further action needed; the watch is now part of the worksheet.

            return wb;
        }
    }
}