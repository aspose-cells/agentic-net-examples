// Title: How to extract external data connection details from an Excel pivot table using Aspose.Cells for .NET (C#)
// Common Searches: C# code to list external connections of a pivot table with Aspose.Cells | Aspose.Cells GetSourceDataConnections example for auditing pivot table data sources | Retrieve pivot table external connection properties in a .xlsx workbook using Aspose.Cells | How to fallback to ExternalConnectionDataSource when GetSourceDataConnections is unavailable in Aspose.Cells | Enumerate external data sources of Excel pivot tables in .NET
// Tags: Aspose.Cells GetSourceDataConnections API | pivot table external connection enumeration .NET | audit Excel pivot data sources C# | fallback to ExternalConnectionDataSource property | extract connection string from Excel pivot using Aspose

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.ExternalConnections;

namespace PivotExternalConnectionAuditor
{
    // The sample loads an Excel workbook, walks through each worksheet and its pivot tables, and uses the GetSourceDataConnections() method (with a fallback to the obsolete ExternalConnectionDataSource property) to retrieve details of external data connections. For every connection it prints Id, Name, ClassType, ConnectionString, RefreshOnLoad, BackgroundRefresh, IsDeleted, and IsNew, while handling missing files, absent pivots, and runtime exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the workbook file to process.
            string workbookPath = args.Length > 0 ? args[0] : "SamplePivotWorkbook.xlsx";

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: The file \"{workbookPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);
                Console.WriteLine($"Loaded workbook: {Path.GetFileName(workbookPath)}");

                bool anyPivotFound = false;

                // Iterate through all worksheets.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Iterate through all pivot tables on the current worksheet.
                    foreach (PivotTable pivot in sheet.PivotTables)
                    {
                        anyPivotFound = true;
                        Console.WriteLine();
                        Console.WriteLine($"Worksheet: \"{sheet.Name}\", PivotTable: \"{pivot.Name}\"");

                        // Preferred API (non‑obsolete) – GetSourceDataConnections().
                        // This method returns an array of ExternalConnection objects that represent
                        // the external data sources used by the pivot table.
                        ExternalConnection[] connections = null;
                        try
                        {
                            // The exact signature in Aspose.Cells 23.x is:
                            // public ExternalConnection[] GetSourceDataConnections()
                            connections = pivot.GetSourceDataConnections();
                        }
                        catch (MissingMethodException)
                        {
                            // Fallback for older versions where the method may not exist.
                            // Use the obsolete property ExternalConnectionDataSource (single connection).
                            Console.WriteLine("Warning: GetSourceDataConnections() not available in this version. Falling back to ExternalConnectionDataSource property (obsolete).");
                            ExternalConnection singleConn = pivot.ExternalConnectionDataSource;
                            if (singleConn != null)
                            {
                                connections = new[] { singleConn };
                            }
                        }

                        if (connections == null || connections.Length == 0)
                        {
                            Console.WriteLine("  No external data connections associated with this pivot table.");
                            continue;
                        }

                        // Output details for each external connection.
                        for (int i = 0; i < connections.Length; i++)
                        {
                            ExternalConnection conn = connections[i];
                            Console.WriteLine($"  Connection #{i + 1}:");
                            Console.WriteLine($"    Id                : {conn.Id}");
                            Console.WriteLine($"    Name              : {conn.Name}");
                            Console.WriteLine($"    Class Type        : {conn.ClassType}");
                            Console.WriteLine($"    Connection String : {conn.ConnectionString}");
                            Console.WriteLine($"    Refresh On Load   : {conn.RefreshOnLoad}");
                            Console.WriteLine($"    Background Refresh: {conn.BackgroundRefresh}");
                            Console.WriteLine($"    Is Deleted        : {conn.IsDeleted}");
                            Console.WriteLine($"    Is New            : {conn.IsNew}");
                        }
                    }
                }

                if (!anyPivotFound)
                {
                    Console.WriteLine("No pivot tables were found in the workbook.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
                Console.WriteLine("Stack Trace:");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
