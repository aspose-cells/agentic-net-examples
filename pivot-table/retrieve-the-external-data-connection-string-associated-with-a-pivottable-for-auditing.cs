// Title: How to extract external data connection strings from Excel PivotTables using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells get external connection string of a PivotTable | list all data source connections for a PivotTable with Aspose.Cells | audit Excel workbook for PivotTable external connections using Aspose.Cells | retrieve ExternalConnection objects from a PivotTable in .NET | Aspose.Cells GetSourceDataConnections example C#
// Tags: Aspose.Cells GetSourceDataConnections API | C# enumerate PivotTable external connections | Excel workbook PivotTable connection audit | Aspose.Cells ExternalConnection properties | obsolete ExternalConnectionDataSource usage

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.ExternalConnections;

namespace PivotExternalConnectionAudit
{
    // The sample loads an Excel workbook, scans each worksheet for PivotTables, and calls PivotTable.GetSourceDataConnections() to obtain all associated ExternalConnection objects. It prints details such as name, ID, class type, connection string, and refresh settings. The code also demonstrates accessing the deprecated ExternalConnectionDataSource property for backward‑compatibility audits, handling any exceptions, and reports when no PivotTables or connections are found.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the workbook file to process.
            string workbookPath;
            if (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
            {
                workbookPath = args[0];
            }
            else
            {
                Console.WriteLine("Please enter the full path to the Excel workbook containing the PivotTable:");
                workbookPath = Console.ReadLine()?.Trim();
            }

            if (string.IsNullOrEmpty(workbookPath))
            {
                Console.WriteLine("No workbook path supplied. Exiting.");
                return;
            }

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"File not found: {workbookPath}");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);
                bool pivotFound = false;

                // Iterate through all worksheets.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    PivotTableCollection pivots = sheet.PivotTables;
                    if (pivots == null || pivots.Count == 0)
                        continue;

                    // Process each PivotTable in the worksheet.
                    for (int i = 0; i < pivots.Count; i++)
                    {
                        PivotTable pivot = pivots[i];
                        pivotFound = true;

                        Console.WriteLine($"Worksheet: \"{sheet.Name}\", PivotTable: \"{pivot.Name}\"");

                        // Modern API – GetSourceDataConnections()
                        // Returns an array of ExternalConnection objects.
                        ExternalConnection[] connections = pivot.GetSourceDataConnections();

                        if (connections == null || connections.Length == 0)
                        {
                            Console.WriteLine("  No external data connections associated with this PivotTable.");
                        }
                        else
                        {
                            for (int c = 0; c < connections.Length; c++)
                            {
                                ExternalConnection conn = connections[c];
                                Console.WriteLine($"  Connection #{c + 1}:");
                                Console.WriteLine($"    Name               : {conn.Name}");
                                Console.WriteLine($"    Id                 : {conn.Id}");
                                Console.WriteLine($"    Class Type         : {conn.ClassType}");
                                Console.WriteLine($"    Connection String  : {conn.ConnectionString}");
                                Console.WriteLine($"    Refresh On Load    : {conn.RefreshOnLoad}");
                                Console.WriteLine($"    Background Refresh : {conn.BackgroundRefresh}");
                            }
                        }

                        // Demonstrate the obsolete property (if still available).
                        try
                        {
#pragma warning disable CS0618 // Suppress obsolete warning intentionally for audit purposes
                            ExternalConnection obsoleteConn = pivot.ExternalConnectionDataSource;
#pragma warning restore CS0618

                            if (obsoleteConn != null)
                            {
                                Console.WriteLine("  (Obsolete) ExternalConnectionDataSource:");
                                Console.WriteLine($"    Name              : {obsoleteConn.Name}");
                                Console.WriteLine($"    Connection String : {obsoleteConn.ConnectionString}");
                            }
                        }
                        catch (Exception exObsolete)
                        {
                            // Property may not be available in newer versions.
                            Console.WriteLine($"  Unable to access obsolete ExternalConnectionDataSource: {exObsolete.Message}");
                        }

                        Console.WriteLine(); // Blank line between pivot tables.
                    }
                }

                if (!pivotFound)
                {
                    Console.WriteLine("No PivotTables were found in the workbook.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine($"Stack Trace: {ex.StackTrace}");
            }
        }
    }
}
