// Title: Extract CommandText, CommandType, and ConnectionInfo from DBConnection objects in an Excel workbook using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells read DBConnection command text from an Excel file | Retrieve DBConnection properties like CommandType and ConnectionInfo with Aspose.Cells .NET | List external data connections and their command details in a workbook using Aspose.Cells | How to get connection string and command of a DBConnection in Aspose.Cells | Inspect DBConnection objects in an Excel workbook programmatically with Aspose.Cells
// Tags: Aspose.Cells extract DBConnection properties | enumerate external data connections Excel .NET | read DBConnection command text C# | inspect DBConnection command type Aspose.Cells | retrieve connection info from Excel workbook

using System;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace AsposeCellsDBConnectionInspector
{
    // The example loads an Excel workbook with Aspose.Cells, accesses its DataConnections collection, iterates through each ExternalConnection, identifies DBConnection instances, and prints their Name, Command (CommandText), CommandType, ConnectionInfo, and ConnectionString to the console.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the workbook file to open.
            string workbookPath;
            if (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
            {
                workbookPath = args[0];
            }
            else
            {
                Console.Write("Enter the full path to the Excel workbook: ");
                workbookPath = Console.ReadLine()?.Trim();
            }

            if (string.IsNullOrEmpty(workbookPath))
            {
                Console.WriteLine("No workbook path provided. Exiting.");
                return;
            }

            if (!System.IO.File.Exists(workbookPath))
            {
                Console.WriteLine($"File not found: {workbookPath}");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);
                Console.WriteLine($"Workbook loaded: {workbookPath}");
                Console.WriteLine();

                // Access the collection of external data connections.
                ExternalConnectionCollection connections = workbook.DataConnections;

                if (connections == null || connections.Count == 0)
                {
                    Console.WriteLine("No external connections found in the workbook.");
                    return;
                }

                int dbConnIndex = 0;
                foreach (ExternalConnection conn in connections)
                {
                    if (conn is DBConnection dbConn)
                    {
                        dbConnIndex++;
                        Console.WriteLine($"DBConnection #{dbConnIndex}");
                        Console.WriteLine($"  Name           : {dbConn.Name}");
                        Console.WriteLine($"  CommandText    : {dbConn.Command}"); // Command property holds the command text.
                        Console.WriteLine($"  CommandType    : {dbConn.CommandType}");
                        // ConnectionInfo is obsolete but still accessible; use with caution.
                        Console.WriteLine($"  ConnectionInfo : {dbConn.ConnectionInfo}");
                        Console.WriteLine($"  ConnectionString: {dbConn.ConnectionString}");
                        Console.WriteLine();
                    }
                }

                if (dbConnIndex == 0)
                {
                    Console.WriteLine("No DBConnection objects found in the workbook.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine("Stack Trace:");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
