using System;
using System.Collections.Generic;
using System.IO;
using System.Threading.Tasks;
using Aspose.Cells;

namespace RefreshQueryTablesConcurrently
{
    class Program
    {
        /// <summary>
        /// Entry point. Expects two arguments:
        /// 1. Path to the input workbook (XLSX, XLS, etc.).
        /// 2. Path where the refreshed workbook will be saved.
        /// </summary>
        static async Task Main(string[] args)
        {
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: RefreshQueryTablesConcurrently <inputWorkbookPath> <outputWorkbookPath>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file not found – {inputPath}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook loaded: {inputPath}");

                // Collect all query tables together with their parent worksheets
                var queryInfos = new List<(Worksheet Sheet, QueryTable Table)>();
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    for (int i = 0; i < sheet.QueryTables.Count; i++)
                    {
                        queryInfos.Add((sheet, sheet.QueryTables[i]));
                    }
                }

                if (queryInfos.Count == 0)
                {
                    Console.WriteLine("No query tables found in the workbook. Nothing to refresh.");
                }
                else
                {
                    Console.WriteLine($"Found {queryInfos.Count} query table(s). Refreshing...");

                    // Enable background refresh for each external connection (if any)
                    foreach (var info in queryInfos)
                    {
                        if (info.Table.ExternalConnection != null)
                        {
                            info.Table.ExternalConnection.BackgroundRefresh = true;
                        }
                    }

                    // Refresh all external data connections (including query tables)
                    try
                    {
                        workbook.RefreshAll();
                        Console.WriteLine("All query tables have been refreshed.");
                    }
                    catch (Exception refreshEx)
                    {
                        Console.WriteLine($"Error during refresh: {refreshEx.Message}");
                    }
                }

                // Ensure the output directory exists
                string? outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook with refreshed data
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved with refreshed data to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }

            await Task.CompletedTask;
        }
    }
}