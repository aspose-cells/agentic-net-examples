// Title: Configure Aspose.Cells DBConnection to execute a stored procedure using OLEDBCommandType.SqlStatement in C#
// Common Searches: how to set OLEDBCommandType.SqlStatement for a stored procedure in Aspose.Cells C# | Aspose.Cells DBConnection example that runs a SQL Server stored procedure | C# code to add an external DBConnection and call a stored procedure in an Excel workbook | disable background refresh for Aspose.Cells DBConnection | save an Excel file after configuring a DBConnection with a stored procedure command | Aspose.Cells external data connection command property usage in C#
// Tags: Aspose.Cells DBConnection OLEDBCommandType SqlStatement | execute stored procedure via Aspose.Cells external connection | C# configure DBConnection command property | disable background refresh Aspose.Cells DBConnection | save workbook with configured DBConnection | SQL Server OLE DB connection string Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace AsposeCellsDbConnectionDemo
{
    // The example creates a new Workbook, adds a DBConnection placeholder, sets a friendly name and a SQL Server OLE DB connection string, uses OLEDBCommandType.SqlStatement with an EXEC call to run a stored procedure, disables background refresh, prints the configured settings, and saves the workbook as an Excel file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new empty workbook
                Workbook workbook = new Workbook();

                // Access the collection of external data connections
                ExternalConnectionCollection connections = workbook.DataConnections;

                // Add a new DBConnection placeholder by accessing the index equal to Count
                DBConnection dbConnection = (DBConnection)connections[connections.Count];

                // Optional friendly name
                dbConnection.Name = "StoredProcedureConnection";

                // Set the connection string to the target database
                dbConnection.ConnectionString =
                    "Provider=SQLOLEDB;Data Source=MyServer;Initial Catalog=MyDatabase;Integrated Security=SSPI;";

                // OLEDBCommandType does not have a StoredProcedure enum value.
                // Use SqlStatement and specify the stored procedure call in the Command.
                dbConnection.CommandType = OLEDBCommandType.SqlStatement;
                dbConnection.Command = "EXEC dbo.GetCustomerData";

                // Do not refresh in background
                dbConnection.BackgroundRefresh = false;

                // Output the configured properties
                Console.WriteLine("DBConnection created with the following settings:");
                Console.WriteLine($"  Name            : {dbConnection.Name}");
                Console.WriteLine($"  ConnectionString: {dbConnection.ConnectionString}");
                Console.WriteLine($"  CommandType     : {dbConnection.CommandType}");
                Console.WriteLine($"  Command (SQL)   : {dbConnection.Command}");

                // Save the workbook
                string outputPath = "StoredProcedureConnectionDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Report any errors
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
