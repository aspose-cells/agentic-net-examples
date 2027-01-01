// Title: Retrieve and log the ODBC connection string of an Excel PivotTable using Aspose.Cells for .NET
// Common Searches: Aspose.Cells get ODBC connection string from pivot table in C# | C# read external DBConnection details of Excel pivot tables using Aspose.Cells | Retrieve source data connections of a PivotTable with Aspose.Cells GetSourceDataConnections | Log external database connection string of a pivot table using Aspose.Cells .NET API | Enumerate pivot table external connections in an Excel workbook with Aspose.Cells
// Tags: Aspose.Cells source data connections API | extract ODBC connection string from PivotTable | enumerate external DBConnection in Excel C# | log pivot table external connection details | read Excel pivot table data source using Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.ExternalConnections;

namespace RetrievePivotOdbcConnection
{
    // The example loads an Excel workbook, iterates through each worksheet and its pivot tables, calls GetSourceDataConnections on each pivot, identifies DBConnection objects (ODBC/OLE DB), and writes their properties—including the connection string—to the console, reporting when no such connections are present.
    class Program
    {
        /// <param name="args">
        /// Optional command‑line argument: full path to the workbook that contains the pivot table.
        /// If omitted, the program looks for "PivotWithOdbc.xlsx" in the executable directory.
        /// </param>
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Determine the workbook file to open.
            // -----------------------------------------------------------------
            string workbookPath = args.Length > 0
                ? args[0]
                : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "PivotWithOdbc.xlsx");

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found at \"{workbookPath}\".");
                return;
            }

            try
            {
                // -----------------------------------------------------------------
                // 2. Load the workbook.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook(workbookPath);

                // -----------------------------------------------------------------
                // 3. Iterate through all worksheets and their pivot tables.
                // -----------------------------------------------------------------
                bool anyConnectionFound = false;

                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    if (sheet.PivotTables == null || sheet.PivotTables.Count == 0)
                        continue; // No pivot tables on this sheet.

                    for (int i = 0; i < sheet.PivotTables.Count; i++)
                    {
                        PivotTable pivot = sheet.PivotTables[i];
                        Console.WriteLine($"Processing PivotTable \"{pivot.Name}\" on sheet \"{sheet.Name}\".");

                        // -----------------------------------------------------------------
                        // 4. Retrieve external data connections for the pivot table.
                        //    The recommended API is GetSourceDataConnections().
                        // -----------------------------------------------------------------
                        ExternalConnection[] connections = pivot.GetSourceDataConnections();

                        if (connections == null || connections.Length == 0)
                        {
                            Console.WriteLine("  No external data connections associated with this pivot table.");
                            continue;
                        }

                        // -----------------------------------------------------------------
                        // 5. Examine each connection; if it is a DBConnection (ODBC/OLEDB),
                        //    output its connection string.
                        // -----------------------------------------------------------------
                        foreach (ExternalConnection conn in connections)
                        {
                            // DBConnection represents ODBC/OLE DB connections.
                            if (conn is DBConnection dbConn)
                            {
                                anyConnectionFound = true;
                                Console.WriteLine("  External DB Connection Details:");
                                Console.WriteLine($"    Id               : {dbConn.Id}");
                                Console.WriteLine($"    Name             : {dbConn.Name}");
                                Console.WriteLine($"    Class Type       : {dbConn.ClassType}");
                                Console.WriteLine($"    Connection String: {dbConn.ConnectionString}");
                                Console.WriteLine($"    Command          : {dbConn.Command}");
                                Console.WriteLine($"    Command Type     : {dbConn.CommandType}");
                                Console.WriteLine($"    Background Refresh: {dbConn.BackgroundRefresh}");
                            }
                            else
                            {
                                // Other types (e.g., WebQueryConnection) can be logged as well.
                                Console.WriteLine($"  Non‑DB external connection of type {conn.ClassType} found. Name: {conn.Name}");
                            }
                        }
                    }
                }

                if (!anyConnectionFound)
                {
                    Console.WriteLine("No ODBC (DBConnection) external connection strings were found in any pivot table.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
