// Title: How to Append a WHERE Filter to a DBConnection Command in Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells add WHERE clause to DBConnection command text | modify DBConnection.Command to filter rows in an Excel workbook using Aspose.Cells | append filter condition to existing DBConnection SQL statement in Aspose.Cells .NET | how to dynamically add a WHERE filter to an external data connection in Aspose.Cells | Aspose.Cells DBConnection command update with conditional WHERE clause
// Tags: Aspose.Cells DBConnection command text update | C# external DB connection filter clause | Excel workbook DBConnection SQL modification | Aspose.Cells add WHERE condition to data connection | dynamic SQL filter for Aspose.Cells DBConnection

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace AsposeCellsDbConnectionDemo
{
    // The example loads or creates an Excel workbook, adds a DBConnection to its DataConnections collection, sets an OLE DB connection string and a base SELECT query, then builds a WHERE filter (e.g., Department = 'Sales') and intelligently appends it—using AND if a WHERE already exists or adding a new WHERE otherwise—updates the DBConnection.Command, and saves the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the workbook that will contain the DB connection.
            // If the file does not exist, a new workbook will be created.
            string workbookPath = "DbConnectionDemo.xlsx";

            Workbook workbook = null;

            try
            {
                // Load an existing workbook if it exists; otherwise create a new one.
                if (File.Exists(workbookPath))
                {
                    workbook = new Workbook(workbookPath);
                    Console.WriteLine($"Loaded existing workbook: {workbookPath}");
                }
                else
                {
                    workbook = new Workbook();
                    Console.WriteLine("Created a new workbook.");
                }

                // Access the collection of external data connections.
                ExternalConnectionCollection connections = workbook.DataConnections;

                // Add a new DBConnection to the collection.
                // The collection index equal to Count returns a new placeholder object.
                DBConnection dbConnection = (DBConnection)connections[connections.Count];
                Console.WriteLine("Added a new DBConnection to the workbook.");

                // Set the basic connection string (adjust to your environment).
                dbConnection.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\\Data\\SampleDatabase.mdb;";
                dbConnection.CommandType = OLEDBCommandType.SqlStatement;

                // Initial command without filter.
                string baseCommand = "SELECT EmployeeID, FirstName, LastName, Department FROM Employees";
                dbConnection.Command = baseCommand;
                Console.WriteLine($"Initial Command set to: {dbConnection.Command}");

                // ---- Task: Modify CommandText to include a filter clause ----
                string filterClause = "WHERE Department = 'Sales'";

                // Append filter appropriately.
                string modifiedCommand;
                if (dbConnection.Command.IndexOf("WHERE", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    // Existing WHERE clause – append with AND.
                    modifiedCommand = $"{dbConnection.Command} AND {filterClause.Substring(6)}";
                }
                else
                {
                    // No WHERE clause – simply add it.
                    modifiedCommand = $"{dbConnection.Command} {filterClause}";
                }

                // Apply the modified command back to the DBConnection.
                dbConnection.Command = modifiedCommand;
                Console.WriteLine($"Modified Command set to: {dbConnection.Command}");

                // Note: DBConnection does not expose a Refresh method.
                // Refreshing the connection is optional and requires a valid data source.
                // The following block is kept for demonstration and will be skipped if not supported.
                try
                {
                    // If a Refresh method becomes available in future versions, it can be called here.
                    // dbConnection.Refresh();
                    Console.WriteLine("Refresh operation is not supported in this version of Aspose.Cells.");
                }
                catch (Exception refreshEx)
                {
                    Console.WriteLine($"Refresh failed (expected if data source is not reachable): {refreshEx.Message}");
                }

                // Save the workbook with the updated DBConnection.
                workbook.Save(workbookPath);
                Console.WriteLine($"Workbook saved as: {workbookPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
