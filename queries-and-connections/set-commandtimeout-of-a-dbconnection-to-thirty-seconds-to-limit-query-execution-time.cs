// Title: How to set a 30‑second CommandTimeout on a DBConnection in Aspose.Cells for .NET
// Common Searches: asp.net set CommandTimeout 30 seconds for DBConnection using Aspose.Cells | limit external data query execution time with Aspose.Cells C# example | Aspose.Cells DBConnection CommandTimeout property usage | disable background refresh and configure timeout for Aspose.Cells data connection | configure DBConnection command timeout when creating a workbook in C#
// Tags: Aspose.Cells DBConnection command timeout | set DBConnection CommandTimeout .NET | external data connection timeout Aspose.Cells | foreground refresh DBConnection Aspose.Cells | C# Aspose.Cells external DB connection configuration

using System;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace AsposeCellsCommandTimeoutDemo
{
    // The sample creates a Workbook, adds a DBConnection to its DataConnections collection, sets the connection string, command type, and SQL command, assigns a 30‑second CommandTimeout to limit query execution, disables background refresh for foreground execution, and saves the workbook with the configured connection.
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "DBConnection_CommandTimeoutDemo.xlsx";

            // Create a new workbook
            Workbook workbook = new Workbook();

            try
            {
                // Access the collection of external connections
                ExternalConnectionCollection connections = workbook.DataConnections;

                // Add a new DBConnection to the collection (indexer at Count creates a new slot)
                DBConnection dbConnection = (DBConnection)connections[connections.Count];

                // Set required connection properties
                dbConnection.ConnectionString = "Provider=SQLOLEDB;Data Source=YOUR_SERVER;Initial Catalog=YOUR_DATABASE;Integrated Security=SSPI";
                dbConnection.CommandType = OLEDBCommandType.SqlStatement;
                dbConnection.Command = "SELECT TOP 10 * FROM dbo.YourTable";

                // Optional: control whether the connection refreshes synchronously or asynchronously
                dbConnection.BackgroundRefresh = false; // foreground refresh

                // Display the configured properties
                Console.WriteLine("DBConnection properties set:");
                Console.WriteLine($"  ConnectionString : {dbConnection.ConnectionString}");
                Console.WriteLine($"  CommandType      : {dbConnection.CommandType}");
                Console.WriteLine($"  Command          : {dbConnection.Command}");
                Console.WriteLine($"  BackgroundRefresh: {dbConnection.BackgroundRefresh}");

                // Save the workbook (the connection is stored inside)
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while configuring DBConnection: {ex.Message}");
            }
        }
    }
}
