using System;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace DisableBackgroundRefreshDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the resulting workbook will be saved
            const string outputPath = "DBConnection_NoBackgroundRefresh.xlsx";

            try
            {
                // Create a new empty workbook
                Workbook workbook = new Workbook();

                // Access the collection that holds external data connections
                ExternalConnectionCollection connections = workbook.DataConnections;

                // Add a new DBConnection to the collection.
                // The index equal to Count returns a new (empty) connection object ready for configuration.
                DBConnection dbConnection = (DBConnection)connections[connections.Count];

                // ------------------------------------------------------------
                // Configure the DBConnection – replace the placeholder values
                // with a real connection string, command type and command that
                // match your SQL Server environment.
                // ------------------------------------------------------------
                dbConnection.ConnectionString = "Provider=SQLOLEDB;Data Source=YOUR_SERVER;Initial Catalog=YOUR_DATABASE;Integrated Security=SSPI;";
                dbConnection.CommandType = OLEDBCommandType.SqlStatement; // Use a SQL statement
                dbConnection.Command = "SELECT TOP 10 * FROM dbo.YourTable";

                // Disable background refresh to force synchronous (sequential) execution
                dbConnection.BackgroundRefresh = false;

                // Optional: give the connection a friendly name for easier identification
                dbConnection.Name = "MySqlConnection_NoBackgroundRefresh";

                // Output the configured properties to the console for verification
                Console.WriteLine("DBConnection created with the following settings:");
                Console.WriteLine($"  Name               : {dbConnection.Name}");
                Console.WriteLine($"  ConnectionString   : {dbConnection.ConnectionString}");
                Console.WriteLine($"  CommandType        : {dbConnection.CommandType}");
                Console.WriteLine($"  Command            : {dbConnection.Command}");
                Console.WriteLine($"  BackgroundRefresh  : {dbConnection.BackgroundRefresh}");

                // Save the workbook – the connection settings are persisted inside the file
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Any exception (e.g., invalid connection string, file I/O errors) will be reported here
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine($"Stack Trace: {ex.StackTrace}");
            }
        }
    }
}