// Title: Concurrent refresh of all QueryTables in an Excel workbook using Aspose.Cells for .NET
// Common Searches: how to refresh all query tables in an Excel file concurrently with Aspose.Cells C# | parallel processing of QueryTable objects in Aspose.Cells .NET | run multiple QueryTable refresh tasks simultaneously using Aspose.Cells | async method to iterate worksheets and refresh query tables in Aspose.Cells | disable background refresh for external connections when processing query tables Aspose.Cells
// Tags: concurrent query table processing Aspose.Cells | parallel QueryTable refresh .NET | async workbook query tables Aspose.Cells | external connection background refresh setting Aspose.Cells | C# iterate worksheets query tables Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using System.Threading.Tasks;
using Aspose.Cells;

namespace RefreshQueryTablesConcurrently
{
    // The example loads an Excel workbook with Aspose.Cells, enumerates each worksheet's QueryTables, and launches a separate Task for each table to achieve concurrent processing. It disables background refresh on external connections, logs progress, awaits all tasks with Task.WhenAll, and finally saves the workbook.
    class Program
    {
        // Entry point – async Main is supported from C# 7.1 onward
        static async Task Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: RefreshQueryTablesConcurrently <inputWorkbookPath> <outputWorkbookPath>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook \"{Path.GetFileName(inputPath)}\" successfully.");

                // Refresh all query tables concurrently
                await RefreshAllQueryTablesAsync(workbook);

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook after all refreshes have completed
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\" after processing query tables.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="workbook">The workbook containing query tables.</param>
        /// <returns>A task that completes when all query tables have been processed.</returns>
        private static async Task RefreshAllQueryTablesAsync(Workbook workbook)
        {
            var refreshTasks = new List<Task>();

            // Iterate through each worksheet and its QueryTables collection
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                foreach (QueryTable queryTable in sheet.QueryTables)
                {
                    // Capture the current queryTable in a local variable for the lambda
                    QueryTable qt = queryTable;

                    // Create a task that performs the placeholder refresh synchronously.
                    Task refreshTask = Task.Run(() =>
                    {
                        try
                        {
                            Console.WriteLine($"Processing QueryTable \"{qt.Name}\" on sheet \"{sheet.Name}\" (ConnectionId: {qt.ConnectionId})...");

                            // If the query table uses an external connection, ensure it does not refresh in background.
                            if (qt.ExternalConnection != null)
                            {
                                qt.ExternalConnection.BackgroundRefresh = false;
                            }

                            // Placeholder for actual refresh logic.
                            // Aspose.Cells currently does not provide a direct method to refresh a QueryTable.
                            // Insert custom data retrieval or use external APIs here if needed.
                            Console.WriteLine($"QueryTable \"{qt.Name}\" processed (no native refresh method).");
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Error processing QueryTable \"{qt.Name}\": {ex.Message}");
                        }
                    });

                    refreshTasks.Add(refreshTask);
                }
            }

            if (refreshTasks.Count == 0)
            {
                Console.WriteLine("No query tables were found in the workbook.");
                return;
            }

            // Await all processing operations to complete.
            await Task.WhenAll(refreshTasks);
            Console.WriteLine("All query tables have been processed.");
        }
    }
}
