// Title: How to list cells monitored by the Watch Window in an Excel workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# get list of cells in watch window | retrieve watched cells from an Excel file with Aspose.Cells .NET | enumerate CellWatchCollection for each worksheet using Aspose.Cells | generate a report of watch window cells in C# Aspose.Cells | list monitored cell addresses from a workbook via Aspose.Cells API
// Tags: CellWatchCollection enumeration Aspose.Cells | watch window cell extraction .NET | list monitored cells Excel Aspose.Cells | worksheet CellWatches iteration C# | generate watch window report Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace WatchWindowReporter
{
    // The example loads an Excel workbook, iterates through its worksheets, accesses each sheet's CellWatchCollection, and prints the worksheet name, watched cell name, row, and column to the console, enabling a watch‑window cell report.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Determine the workbook file path
                string workbookPath;
                if (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
                {
                    workbookPath = args[0];
                }
                else
                {
                    workbookPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Sample.xlsx");
                }

                // Validate file existence
                if (!File.Exists(workbookPath))
                {
                    Console.Error.WriteLine($"Error: Workbook file not found at \"{workbookPath}\".");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);
                Console.WriteLine($"Loaded workbook: {Path.GetFileName(workbookPath)}");
                Console.WriteLine();

                // Report header
                Console.WriteLine("Watch Window Cells Report");
                Console.WriteLine(new string('=', 30));
                Console.WriteLine("{0,-20} {1,-10} {2,-10} {3,-10}", "Worksheet", "CellName", "Row", "Column");
                Console.WriteLine(new string('-', 55));

                // Iterate through worksheets and list watched cells
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    CellWatchCollection watches = sheet.CellWatches;

                    if (watches == null || watches.Count == 0)
                        continue;

                    for (int i = 0; i < watches.Count; i++)
                    {
                        CellWatch watch = watches[i];
                        Console.WriteLine("{0,-20} {1,-10} {2,-10} {3,-10}",
                            sheet.Name,
                            watch.CellName,
                            watch.Row,
                            watch.Column);
                    }
                }

                Console.WriteLine();
                Console.WriteLine("Report generation completed.");
            }
            catch (Exception ex)
            {
                // Output full exception details
                Console.Error.WriteLine("An unexpected error occurred:");
                Console.Error.WriteLine(ex.ToString());
            }
        }
    }
}
