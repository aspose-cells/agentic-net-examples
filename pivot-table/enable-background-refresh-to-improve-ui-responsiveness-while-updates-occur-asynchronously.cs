// Title: C# example: enable background refresh for external data connections and pivot tables in an Aspose.Cells workbook
// Common Searches: c# enable background refresh for external data connections in Aspose.Cells | how to refresh all connections asynchronously with Aspose.Cells .NET | set BackgroundRefresh = true for every data connection in a workbook using Aspose.Cells | run workbook.RefreshAll on a background thread to avoid UI blocking in C# | refresh pivot tables without freezing the UI using Aspose.Cells
// Tags: backgroundrefresh property Aspose.Cells | asynchronous workbook refresh Aspose.Cells | refreshall method external connections Aspose.Cells | pivot table background refresh C# | save workbook after data refresh Aspose.Cells

using System;
using System.IO;
using System.Threading.Tasks;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace BackgroundRefreshDemo
{
    // The sample loads a workbook, checks for external data connections, sets each connection's BackgroundRefresh property to true, refreshes all connections and pivot tables on a background thread while reporting progress, and finally saves the refreshed workbook.
    class Program
    {
        // Path to the workbook that contains at least one external data connection.
        private const string InputFilePath = "input.xlsx";
        private const string OutputFilePath = "output.xlsx";

        static async Task Main(string[] args)
        {
            try
            {
                // Verify that the input file exists.
                if (!File.Exists(InputFilePath))
                {
                    Console.WriteLine($"Error: Input file \"{InputFilePath}\" not found.");
                    return;
                }

                // Load the workbook.
                Console.WriteLine("Loading workbook...");
                Workbook workbook = new Workbook(InputFilePath);

                // Ensure the workbook actually contains external connections.
                if (workbook.DataConnections.Count == 0)
                {
                    Console.WriteLine("The workbook does not contain any external data connections.");
                    return;
                }

                // Enable background refresh for each connection.
                Console.WriteLine("Enabling BackgroundRefresh for all connections...");
                foreach (ExternalConnection conn in workbook.DataConnections)
                {
                    Console.WriteLine($"- Connection \"{conn.Name}\": BackgroundRefresh = {conn.BackgroundRefresh} -> true");
                    conn.BackgroundRefresh = true;
                }

                // Start the refresh operation on a background thread.
                Console.WriteLine("Starting asynchronous refresh of external connections...");
                var refreshTask = Task.Run(() => RefreshAllConnections(workbook));

                // Simulate UI responsiveness by reporting progress while the refresh runs.
                while (!refreshTask.IsCompleted)
                {
                    Console.Write(".");
                    await Task.Delay(500); // pause half a second
                }

                // Await the task to capture any exceptions.
                await refreshTask;

                Console.WriteLine("\nRefresh completed successfully.");

                // Save the workbook with refreshed data.
                Console.WriteLine($"Saving refreshed workbook to \"{OutputFilePath}\"...");
                workbook.Save(OutputFilePath, SaveFormat.Xlsx);
                Console.WriteLine("Workbook saved.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"\nUnhandled exception: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="workbook">The workbook whose connections will be refreshed.</param>
        private static void RefreshAllConnections(Workbook workbook)
        {
            try
            {
                // RefreshAll refreshes external data connections (respecting BackgroundRefresh) and pivot tables.
                workbook.RefreshAll();
            }
            catch (Exception refreshEx)
            {
                Console.WriteLine($"\nError during data connection refresh: {refreshEx.Message}");
                throw; // re‑throw to be observed by the awaiting task
            }
        }
    }
}
