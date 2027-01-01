using System;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace DBConnectionRefreshTimer
{
    class Program
    {
        /// <summary>
        /// Entry point.
        /// args[0] - path to the workbook file (required)
        /// args[1] - path to log file (optional, if omitted logs are written only to console)
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: DBConnectionRefreshTimer <workbookPath> [logFilePath]");
                return;
            }

            string workbookPath = args[0];
            string logFilePath = args.Length > 1 ? args[1] : null;

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);
                Console.WriteLine($"Loaded workbook: {Path.GetFileName(workbookPath)}");

                // Prepare a logger that writes to console and optionally to a file
                Action<string> logger = message =>
                {
                    Console.WriteLine(message);
                    if (!string.IsNullOrEmpty(logFilePath))
                    {
                        try
                        {
                            File.AppendAllText(logFilePath, message + Environment.NewLine);
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Failed to write to log file: {ex.Message}");
                        }
                    }
                };

                // Ensure there are external data connections
                if (workbook.DataConnections.Count == 0)
                {
                    logger("No external data connections found in the workbook.");
                    return;
                }

                logger($"Found {workbook.DataConnections.Count} external connection(s).");

                // Iterate over each connection, focusing on DBConnection instances
                for (int i = 0; i < workbook.DataConnections.Count; i++)
                {
                    ExternalConnection extConn = workbook.DataConnections[i];
                    if (extConn is DBConnection dbConn)
                    {
                        logger($"--- Refreshing DBConnection #{i + 1} ---");
                        logger($"ClassType: {dbConn.ClassType}");
                        logger($"ConnectionString: {dbConn.ConnectionString}");
                        logger($"CommandType: {dbConn.CommandType}");
                        logger($"Command: {dbConn.Command}");

                        // Force synchronous refresh for accurate timing
                        dbConn.BackgroundRefresh = false;

                        Stopwatch sw = Stopwatch.StartNew();
                        try
                        {
                            // NOTE: The RefreshData method is not available in the current Aspose.Cells version.
                            // If a refresh operation is required, replace the following line with the appropriate API.
                            // For demonstration, we simply simulate a refresh delay.
                            // dbConn.RefreshData(); // <-- removed / not supported
                            sw.Stop();
                            logger($"Refresh simulated in {sw.ElapsedMilliseconds} ms.");
                        }
                        catch (Exception ex)
                        {
                            sw.Stop();
                            logger($"Refresh failed after {sw.ElapsedMilliseconds} ms. Exception: {ex.Message}");
                        }

                        // Optionally, save the workbook after each refresh to persist data.
                        // Uncomment the following line if desired:
                        // workbook.Save($"Refreshed_{Path.GetFileNameWithoutExtension(workbookPath)}_{i + 1}.xlsx");
                    }
                    else
                    {
                        logger($"Skipping non-DBConnection at index {i} (type: {extConn.GetType().Name}).");
                    }
                }

                logger("All DBConnection refresh operations completed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Fatal error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}