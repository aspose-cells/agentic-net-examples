// Title: How to read CommandText, CommandType, and ConnectionString from DBConnection objects in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells retrieve DBConnection CommandText from an Excel workbook | list all external DB connections and their properties with Aspose.Cells .NET | get CommandType and ConnectionString of Excel data connections using Aspose.Cells | inspect obsolete ConnectionInfo of DBConnection in Aspose.Cells C# example | programmatically enumerate DBConnection objects in a .xlsx file with Aspose.Cells
// Tags: Aspose.Cells read DBConnection properties | enumerate external data connections C# | extract CommandText from Excel DBConnection | retrieve ConnectionString Aspose.Cells | inspect CommandType of Excel data connection

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace AsposeCellsDBConnectionInspector
{
    // The sample loads an Excel workbook with Aspose.Cells, accesses its DataConnections collection, iterates through each ExternalConnection, identifies DBConnection instances, and prints their Name, Command (CommandText), CommandType, obsolete ConnectionInfo, and current ConnectionString to the console.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the workbook file path
            string filePath;
            if (args.Length > 0)
            {
                filePath = args[0];
            }
            else
            {
                Console.Write("Enter the full path to the Excel workbook: ");
                filePath = Console.ReadLine()?.Trim();
            }

            if (string.IsNullOrEmpty(filePath))
            {
                Console.WriteLine("No file path provided. Exiting.");
                return;
            }

            if (!File.Exists(filePath))
            {
                Console.WriteLine($"File not found: {filePath}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(filePath);

                // Access the collection of external connections
                ExternalConnectionCollection connections = workbook.DataConnections;

                bool foundDbConnection = false;

                foreach (ExternalConnection connection in connections)
                {
                    if (connection is DBConnection dbConn)
                    {
                        foundDbConnection = true;
                        Console.WriteLine("=== DBConnection ===");
                        Console.WriteLine($"Name               : {dbConn.Name}");
                        Console.WriteLine($"CommandText (Command): {dbConn.Command}");
                        Console.WriteLine($"CommandType        : {dbConn.CommandType}");
                        // ConnectionInfo is marked obsolete but still accessible
                        Console.WriteLine($"ConnectionInfo (obsolete): {dbConn.ConnectionInfo}");
                        // Show the modern alternative as well
                        Console.WriteLine($"ConnectionString   : {dbConn.ConnectionString}");
                        Console.WriteLine();
                    }
                }

                if (!foundDbConnection)
                {
                    Console.WriteLine("No DBConnection objects were found in the workbook.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
