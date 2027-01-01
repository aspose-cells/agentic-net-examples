// Title: Configure Aspose.Cells DBConnection for Integrated Windows Authentication using C#
// Common Searches: Aspose.Cells C# DBConnection integrated security connection string example | How to use Windows authentication with Aspose.Cells external data connection | Set Integrated Security=SSPI in Aspose.Cells DBConnection for SQL Server | Create workbook with DBConnection that uses integrated Windows auth in C# | Aspose.Cells DataConnections integrated authentication tutorial
// Tags: Aspose.Cells DBConnection integrated authentication | C# DBConnection connection string SQLOLEDB | Aspose.Cells external OLEDB command TableName | Workbook save with external DBConnection | Integrated Security SSPI Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace AsposeCellsDbConnectionIntegratedAuth
{
    // The example creates a new Workbook, adds a DBConnection through the DataConnections collection, sets its ConnectionString to use SQLOLEDB with Integrated Security=SSPI for Windows authentication, configures the command type as TableName and specifies the target table, adds an optional description, saves the workbook as an .xlsx file, and prints the connection details while handling any exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "DbConnectionIntegratedAuthDemo.xlsx";

            try
            {
                // Create a new empty workbook
                Workbook workbook = new Workbook();

                // Access the collection of external data connections
                var connections = workbook.DataConnections;

                // Add a new DBConnection instance by retrieving the next index (auto‑creates a new connection)
                DBConnection dbConnection = (DBConnection)connections[connections.Count];

                // Configure the connection string for Integrated Windows Authentication
                dbConnection.ConnectionString =
                    "Provider=SQLOLEDB;" +
                    "Data Source=SERVERNAME;" +
                    "Initial Catalog=DATABASENAME;" +
                    "Integrated Security=SSPI;";

                // Set command type and command (table name)
                dbConnection.CommandType = OLEDBCommandType.TableName;
                dbConnection.Command = "dbo.YourTable";

                // Optional description
                dbConnection.ConnectionDescription = "Demo connection using Integrated Windows Authentication";

                // Save the workbook to persist the connection settings
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("DBConnection configured to use Integrated Windows Authentication:");
                Console.WriteLine($"  ConnectionString : {dbConnection.ConnectionString}");
                Console.WriteLine($"  CommandType      : {dbConnection.CommandType}");
                Console.WriteLine($"  Command          : {dbConnection.Command}");
                Console.WriteLine($"  Description      : {dbConnection.ConnectionDescription}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while configuring the DBConnection:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
