// Title: Retrieve external data connection details of a PivotTable with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells get external connections of a PivotTable | How to list source data connections for PivotTables in an Excel file using Aspose.Cells | Audit PivotTable external data sources with Aspose.Cells .NET API | Extract connection string and refresh settings from a PivotTable using Aspose.Cells | Iterate through all PivotTables in a workbook and read their external connections in C#
// Tags: Aspose.Cells GetSourceDataConnections | pivot table external connections C# | enumerate pivot tables workbook Aspose.Cells | audit pivot source data connections | retrieve connection string details Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.ExternalConnections;

namespace PivotExternalConnectionAuditor
{
    // The example loads an Excel workbook with Aspose.Cells, walks through each worksheet and its PivotTables, and uses the GetSourceDataConnections method to fetch and display every external data connection linked to a PivotTable, including ID, name, class type, connection string, refresh options, and status flags.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: PivotExternalConnectionAuditor <ExcelFilePath>");
                return;
            }

            string workbookPath = args[0];

            // Ensure the workbook file exists before attempting to load it
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: The file \"{workbookPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);
                bool anyPivot = false;

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Iterate through all pivot tables in the current worksheet
                    foreach (PivotTable pivot in sheet.PivotTables)
                    {
                        anyPivot = true;
                        Console.WriteLine("------------------------------------------------------------");
                        Console.WriteLine($"Worksheet: {sheet.Name}");
                        Console.WriteLine($"Pivot Table Name: {pivot.Name}");

                        // Use TableRange1 (CellArea) to get the pivot table location
                        CellArea range = pivot.TableRange1;
                        Console.WriteLine($"Pivot Table Location: {range.StartRow},{range.StartColumn} to {range.EndRow},{range.EndColumn}");

                        // Retrieve external connections associated with the pivot table
                        ExternalConnection[] connections = pivot.GetSourceDataConnections();

                        if (connections == null || connections.Length == 0)
                        {
                            Console.WriteLine("No external data connections associated with this pivot table.");
                        }
                        else
                        {
                            Console.WriteLine($"Found {connections.Length} external connection(s):");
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
                }

                if (!anyPivot)
                {
                    Console.WriteLine("The workbook does not contain any pivot tables.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
