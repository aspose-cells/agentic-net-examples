using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace QueryTableMetadataReader
{
    class Program
    {
        static void Main(string[] args)
        {
            // Expect the path to the workbook as the first argument.
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: QueryTableMetadataReader <path-to-workbook>");
                return;
            }

            string workbookPath = args[0];

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: File not found - {workbookPath}");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);

                // Iterate through all worksheets.
                for (int wsIndex = 0; wsIndex < workbook.Worksheets.Count; wsIndex++)
                {
                    Worksheet worksheet = workbook.Worksheets[wsIndex];
                    Console.WriteLine($"Worksheet [{wsIndex}]: \"{worksheet.Name}\"");

                    // If there are no query tables, continue to next sheet.
                    if (worksheet.QueryTables == null || worksheet.QueryTables.Count == 0)
                    {
                        Console.WriteLine("  No query tables found on this sheet.");
                        continue;
                    }

                    // Iterate through each query table on the worksheet.
                    for (int qtIndex = 0; qtIndex < worksheet.QueryTables.Count; qtIndex++)
                    {
                        QueryTable queryTable = worksheet.QueryTables[qtIndex];
                        Console.WriteLine($"  QueryTable [{qtIndex}]: \"{queryTable.Name}\"");

                        try
                        {
                            // ----- Refresh Interval -----
                            // The refresh interval (in minutes) is stored in the associated ExternalConnection.
                            ExternalConnection extConnForRefresh = queryTable.ExternalConnection;
                            int refreshInterval = extConnForRefresh?.RefreshInternal ?? 0;
                            Console.WriteLine($"    Refresh Interval (minutes): {refreshInterval}");

                            // ----- External Connection -----
                            ExternalConnection extConn = queryTable.ExternalConnection;
                            if (extConn == null)
                            {
                                Console.WriteLine("    No external connection associated with this query table.");
                                continue;
                            }

                            // Connection String
                            string connectionString = extConn.ConnectionString ?? "<null>";
                            Console.WriteLine($"    Connection String: {connectionString}");

                            // Command Type (may be null for some connection types)
                            var commandType = extConn.CommandType;
                            Console.WriteLine($"    Command Type: {commandType}");

                            // Command Text (SQL statement, table name, etc.)
                            string command = extConn.Command ?? "<null>";
                            Console.WriteLine($"    Command Text: {command}");

                            // Background Refresh flag (true = async)
                            bool backgroundRefresh = extConn.BackgroundRefresh;
                            Console.WriteLine($"    Background Refresh: {backgroundRefresh}");

                            // Additional type‑specific information (optional)
                            if (extConn is DBConnection)
                            {
                                Console.WriteLine("    Connection Type: DBConnection (OLEDB/ODBC)");
                            }
                            else if (extConn is WebQueryConnection webConn)
                            {
                                Console.WriteLine("    Connection Type: WebQueryConnection");
                                Console.WriteLine($"    URL: {webConn.Url}");
                                Console.WriteLine($"    Is XML: {webConn.IsXml}");
                            }
                            else
                            {
                                Console.WriteLine($"    Connection Type: {extConn.GetType().Name}");
                            }
                        }
                        catch (Exception qtEx)
                        {
                            Console.WriteLine($"    Error processing query table '{queryTable.Name}': {qtEx.Message}");
                        }
                    }
                }

                // Save a copy with a suffix to demonstrate that the workbook can still be saved.
                string outputPath = Path.Combine(
                    Path.GetDirectoryName(workbookPath) ?? ".",
                    Path.GetFileNameWithoutExtension(workbookPath) + "_metadataRead.xlsx");

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved as: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}