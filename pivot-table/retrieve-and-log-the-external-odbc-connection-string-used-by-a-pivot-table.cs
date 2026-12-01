// Title: How to extract and display the ODBC connection string of an Excel pivot table using Aspose.Cells for .NET (C#)
// Common Searches: C# code to get ODBC connection string from a pivot table with Aspose.Cells | Aspose.Cells retrieve external DBConnection details of a pivot table in .NET | list source data connections of an Excel pivot table using Aspose.Cells | log ODBC connection information of a pivot table programmatically in C# | read pivot table external connections and connection string with Aspose.Cells
// Tags: Aspose.Cells GetSourceDataConnections API | C# retrieve ODBC DBConnection from pivot table | Excel pivot table external connection extraction | Aspose.Cells external data connections handling | log pivot table ODBC connection string .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.ExternalConnections;

namespace RetrievePivotOdbcConnection
{
    // The sample loads an Excel workbook, iterates through its worksheets to find pivot tables, uses GetSourceDataConnections to obtain external connections, detects DBConnection (ODBC) objects, and writes their name, ID, class type, connection string and background refresh setting to the console.
    class Program
    {
        /// <param name="args">
        /// Optional command‑line argument: full path to the workbook that contains the pivot table.
        /// If omitted, the program will attempt to load "PivotWithOdbc.xlsx" from the current directory.
        /// </param>
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Load the workbook
            // -----------------------------------------------------------------
            string workbookPath = args.Length > 0 ? args[0] : "PivotWithOdbc.xlsx";

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                Console.WriteLine("Please provide a valid workbook that contains a pivot table with an ODBC connection.");
                return;
            }

            Workbook workbook;
            try
            {
                workbook = new Workbook(workbookPath);
                Console.WriteLine($"Workbook loaded successfully from '{workbookPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 2. Iterate through worksheets and their pivot tables
            // -----------------------------------------------------------------
            bool anyPivotFound = false;
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                if (sheet.PivotTables == null || sheet.PivotTables.Count == 0)
                    continue; // No pivot tables on this sheet

                for (int i = 0; i < sheet.PivotTables.Count; i++)
                {
                    anyPivotFound = true;
                    PivotTable pivot = sheet.PivotTables[i];
                    Console.WriteLine($"Processing PivotTable '{pivot.Name}' on sheet '{sheet.Name}'.");

                    // -----------------------------------------------------------------
                    // 3. Retrieve external data connections for the pivot table
                    // -----------------------------------------------------------------
                    ExternalConnection[] connections = null;
                    try
                    {
                        // GetSourceDataConnections returns an array of ExternalConnection objects
                        connections = pivot.GetSourceDataConnections();
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"  Unable to retrieve source data connections: {ex.Message}");
                        continue;
                    }

                    if (connections == null || connections.Length == 0)
                    {
                        Console.WriteLine("  No external data connections associated with this pivot table.");
                        continue;
                    }

                    // -----------------------------------------------------------------
                    // 4. Look for an ODBC (DBConnection) and log its connection string
                    // -----------------------------------------------------------------
                    bool odbcFound = false;
                    foreach (ExternalConnection conn in connections)
                    {
                        if (conn is DBConnection dbConn)
                        {
                            odbcFound = true;
                            Console.WriteLine("  ODBC Connection Details:");
                            Console.WriteLine($"    Name             : {dbConn.Name}");
                            Console.WriteLine($"    Connection Id    : {dbConn.Id}");
                            Console.WriteLine($"    Connection Type  : {dbConn.ClassType}");
                            Console.WriteLine($"    Connection String: {dbConn.ConnectionString}");
                            Console.WriteLine($"    Background Refresh: {dbConn.BackgroundRefresh}");
                        }
                    }

                    if (!odbcFound)
                    {
                        Console.WriteLine("  No ODBC (DBConnection) found among the external connections.");
                    }
                }
            }

            if (!anyPivotFound)
            {
                Console.WriteLine("No pivot tables were found in the workbook.");
            }

            // -----------------------------------------------------------------
            // 5. Optional: Save any modifications (none in this example)
            // -----------------------------------------------------------------
            // workbook.Save("ModifiedWorkbook.xlsx");
        }
    }
}
