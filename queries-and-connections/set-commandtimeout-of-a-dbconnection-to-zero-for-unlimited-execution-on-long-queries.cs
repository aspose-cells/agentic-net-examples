using System;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace AsposeCellsDBConnectionTimeoutDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the resulting workbook will be saved
            const string outputPath = "DBConnectionTimeoutDemo.xlsx";

            // Create a new workbook (empty)
            Workbook workbook = new Workbook();

            try
            {
                // Access the collection that holds external connections
                ExternalConnectionCollection connections = workbook.DataConnections;

                // Add a new DBConnection to the collection.
                // The collection indexer returns a new instance when accessed at the current Count.
                DBConnection dbConnection = (DBConnection)connections[connections.Count];

                // ------------------------------------------------------------
                // Configure the DBConnection
                // ------------------------------------------------------------

                // 1. Connection string – adjust to your environment.
                //    Example uses OLE DB provider for SQL Server with integrated security.
                dbConnection.ConnectionString = "Provider=SQLOLEDB;Data Source=MyServer;Initial Catalog=MyDatabase;Integrated Security=SSPI;";

                // 2. Command type – SQL statement.
                dbConnection.CommandType = OLEDBCommandType.SqlStatement;

                // 3. The SQL command that may take a long time to execute.
                dbConnection.Command = "SELECT * FROM LargeTable";

                // 4. No CommandTimeout property exists; unlimited timeout is the default behavior.

                // Optional: make the refresh asynchronous (background) if desired.
                dbConnection.BackgroundRefresh = false;

                // ------------------------------------------------------------
                // Refresh the connection to verify that the settings are accepted.
                // ------------------------------------------------------------
                // Note: RefreshAll will attempt to execute the command.
                // In environments without a reachable database, this will throw.
                // Wrap in try/catch to avoid terminating the demo.
                try
                {
                    workbook.RefreshAll();
                    Console.WriteLine("Connection refreshed successfully.");
                }
                catch (Exception refreshEx)
                {
                    Console.WriteLine($"Refresh failed (expected if DB not reachable): {refreshEx.Message}");
                }

                // ------------------------------------------------------------
                // Save the workbook containing the configured DBConnection.
                // ------------------------------------------------------------
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error configuring DBConnection: {ex.Message}");
            }
        }
    }
}