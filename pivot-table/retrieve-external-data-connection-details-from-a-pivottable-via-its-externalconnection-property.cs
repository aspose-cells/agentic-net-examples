// Title: How to read external connection properties of a PivotTable using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# retrieve external connection details from a PivotTable | GetSourceDataConnections method example for PivotTable in Aspose.Cells | Read legacy ExternalConnectionDataSource property of PivotTable with Aspose.Cells | List external data source properties (ID, name, connection string) of PivotTable using Aspose.Cells | Aspose.Cells iterate worksheets and extract PivotTable external connections C#
// Tags: Aspose.Cells GetSourceDataConnections PivotTable | Aspose.Cells ExternalConnectionDataSource legacy property | Aspose.Cells read external connection properties | Aspose.Cells C# external data source details | Aspose.Cells PivotTable external connection metadata

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.ExternalConnections;

namespace AsposeCellsExternalConnectionDemo
{
    // The example loads a workbook, scans each worksheet for PivotTables, and for every PivotTable obtains its external data connections using both the obsolete ExternalConnectionDataSource property and the recommended GetSourceDataConnections() method. It then prints each connection's ID, name, class type, connection string (if available), background refresh flag, refresh‑on‑load flag, and deletion status.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the workbook that contains a PivotTable with an external data connection.
            // Adjust the path as needed. If the file does not exist, the program will inform the user.
            string workbookPath = "PivotWithExternalConnection.xlsx";

            if (!System.IO.File.Exists(workbookPath))
            {
                Console.WriteLine($"File \"{workbookPath}\" not found. Please place a workbook that contains a PivotTable with an external connection at this location.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);

                // Iterate through all worksheets.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Check if the worksheet contains any PivotTables.
                    if (sheet.PivotTables == null || sheet.PivotTables.Count == 0)
                        continue;

                    Console.WriteLine($"Worksheet \"{sheet.Name}\" contains {sheet.PivotTables.Count} PivotTable(s).");

                    // Iterate through each PivotTable.
                    foreach (PivotTable pivot in sheet.PivotTables)
                    {
                        Console.WriteLine($"\nPivotTable Name: {pivot.Name}");

                        // -----------------------------------------------------------------
                        // 1. Retrieve external connection using the (now obsolete) property.
                        // -----------------------------------------------------------------
                        ExternalConnection legacyConnection = pivot.ExternalConnectionDataSource;
                        if (legacyConnection != null)
                        {
                            Console.WriteLine("External connection retrieved via PivotTable.ExternalConnectionDataSource (legacy):");
                            PrintExternalConnectionInfo(legacyConnection);
                        }
                        else
                        {
                            Console.WriteLine("No external connection found via PivotTable.ExternalConnectionDataSource.");
                        }

                        // -----------------------------------------------------------------
                        // 2. Retrieve external connections using the recommended method.
                        // -----------------------------------------------------------------
                        ExternalConnection[] connections = pivot.GetSourceDataConnections();
                        if (connections != null && connections.Length > 0)
                        {
                            Console.WriteLine("External connection(s) retrieved via PivotTable.GetSourceDataConnections():");
                            foreach (ExternalConnection conn in connections)
                            {
                                PrintExternalConnectionInfo(conn);
                            }
                        }
                        else
                        {
                            Console.WriteLine("No external connections returned by GetSourceDataConnections().");
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <param name="conn">The external connection to display.</param>
        private static void PrintExternalConnectionInfo(ExternalConnection conn)
        {
            // Basic identification.
            Console.WriteLine($"  Id               : {conn.Id}");
            Console.WriteLine($"  Name             : {conn.Name}");
            Console.WriteLine($"  Class Type       : {conn.ClassType}");

            // Connection string (if applicable).
            try
            {
                Console.WriteLine($"  Connection String: {conn.ConnectionString}");
            }
            catch
            {
                // Some connection types may not expose a connection string.
                Console.WriteLine("  Connection String: N/A");
            }

            // Refresh settings.
            Console.WriteLine($"  Background Refresh: {conn.BackgroundRefresh}");
            Console.WriteLine($"  Refresh On Load    : {conn.RefreshOnLoad}");
            Console.WriteLine($"  Is Deleted         : {conn.IsDeleted}");
            Console.WriteLine();
        }
    }
}
