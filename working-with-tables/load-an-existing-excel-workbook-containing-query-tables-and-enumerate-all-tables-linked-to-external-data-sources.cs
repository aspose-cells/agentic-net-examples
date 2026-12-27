using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace AsposeCellsQueryTableEnumerator
{
    class Program
    {
        static void Main(string[] args)
        {
            // Expect the path to the Excel file as the first argument.
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: AsposeCellsQueryTableEnumerator <path-to-workbook.xlsx>");
                return;
            }

            string workbookPath = args[0];

            // Verify that the file exists before attempting to load it.
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: File not found at '{workbookPath}'.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);
                Console.WriteLine($"Workbook loaded: {Path.GetFileName(workbookPath)}");
                Console.WriteLine($"Worksheets count: {workbook.Worksheets.Count}");
                Console.WriteLine();

                // Iterate through each worksheet.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Console.WriteLine($"Worksheet: {sheet.Name}");
                    int queryTableCount = sheet.QueryTables.Count;

                    if (queryTableCount == 0)
                    {
                        Console.WriteLine("  No query tables in this worksheet.");
                        continue;
                    }

                    // Enumerate each query table.
                    for (int i = 0; i < queryTableCount; i++)
                    {
                        try
                        {
                            QueryTable qt = sheet.QueryTables[i];
                            Console.WriteLine($"  QueryTable {i + 1}:");
                            Console.WriteLine($"    Name               : {qt.Name}");
                            Console.WriteLine($"    ConnectionId       : {qt.ConnectionId}");

                            // Build a human‑readable address from the ResultRange (top‑left cell).
                            string destAddress = "N/A";
                            if (qt.ResultRange != null)
                            {
                                destAddress = CellsHelper.CellIndexToName(
                                    qt.ResultRange.FirstRow,
                                    qt.ResultRange.FirstColumn);
                            }
                            Console.WriteLine($"    Destination        : {destAddress}");

                            Console.WriteLine($"    PreserveFormatting : {qt.PreserveFormatting}");

                            // Get the associated external connection, if any.
                            ExternalConnection extConn = qt.ExternalConnection;
                            if (extConn != null)
                            {
                                Console.WriteLine("    External Connection Details:");
                                Console.WriteLine($"      Id                : {extConn.Id}");
                                Console.WriteLine($"      Name              : {extConn.Name}");
                                Console.WriteLine($"      ClassType         : {extConn.ClassType}");
                                Console.WriteLine($"      ConnectionString  : {extConn.ConnectionString}");
                                Console.WriteLine($"      RefreshOnLoad     : {extConn.RefreshOnLoad}");
                                Console.WriteLine($"      BackgroundRefresh : {extConn.BackgroundRefresh}");
                            }
                            else
                            {
                                Console.WriteLine("    No external connection associated with this query table.");
                            }
                        }
                        catch (Exception qtEx)
                        {
                            Console.WriteLine($"    Error processing QueryTable {i + 1}: {qtEx.Message}");
                        }
                    }

                    Console.WriteLine();
                }

                // List workbook‑level data connections (useful for tables linked via Data Model).
                ExternalConnectionCollection dataConns = workbook.DataConnections;
                if (dataConns != null && dataConns.Count > 0)
                {
                    Console.WriteLine("Workbook Data Connections:");
                    for (int i = 0; i < dataConns.Count; i++)
                    {
                        ExternalConnection conn = dataConns[i];
                        Console.WriteLine($"  Connection {i + 1}:");
                        Console.WriteLine($"    Id                : {conn.Id}");
                        Console.WriteLine($"    Name              : {conn.Name}");
                        Console.WriteLine($"    ClassType         : {conn.ClassType}");
                        Console.WriteLine($"    ConnectionString  : {conn.ConnectionString}");
                        Console.WriteLine($"    RefreshOnLoad     : {conn.RefreshOnLoad}");
                        Console.WriteLine($"    BackgroundRefresh : {conn.BackgroundRefresh}");
                    }
                }
                else
                {
                    Console.WriteLine("No workbook‑level data connections found.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred while processing the workbook: {ex.Message}");
                Console.WriteLine("Stack Trace:");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}