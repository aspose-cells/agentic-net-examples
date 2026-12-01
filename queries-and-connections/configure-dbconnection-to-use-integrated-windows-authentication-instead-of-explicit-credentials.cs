// Title: How to configure Aspose.Cells DBConnection for Integrated Windows Authentication in C#
// Common Searches: Aspose.Cells C# configure DBConnection for Windows integrated security without username and password | Set CredentialsMethodType to Integrated in Aspose.Cells DBConnection for SQL Server OLE DB | Create workbook with data connection using integrated Windows authentication using Aspose.Cells | C# Aspose.Cells DBConnection connection string for integrated Windows auth | Save Excel file with DBConnection using integrated authentication in Aspose.Cells
// Tags: Aspose.Cells DBConnection integrated Windows authentication | CredentialsMethodType Integrated Aspose.Cells | OLEDB connection string Windows auth C# | Create workbook data connection without credentials Aspose.Cells | Save workbook with DBConnection integrated auth

using System;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace AsposeCellsDBConnectionDemo
{
    // The example creates a new Workbook, adds a DBConnection to its DataConnections collection, sets an OLE DB connection string for a SQL Server without specifying user credentials, configures the command type and target table, sets CredentialsMethodType to Integrated for Windows authentication, adds an optional description, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "DBConnection_IntegratedAuth.xlsx";

            try
            {
                // Create a new empty workbook
                Workbook workbook = new Workbook();

                // Access the collection of data connections
                var connections = workbook.DataConnections;

                // Add a new DBConnection instance (index equal to Count creates a new entry)
                DBConnection dbConnection = (DBConnection)connections[connections.Count];

                // Configure the connection string for Integrated Windows Authentication
                dbConnection.ConnectionString =
                    "Provider=SQLOLEDB;Data Source=YOUR_SERVER_NAME;Initial Catalog=YOUR_DATABASE_NAME;";

                // Set command type and command (table name or query)
                dbConnection.CommandType = OLEDBCommandType.TableName;
                dbConnection.Command = "dbo.YourTable";

                // Use Integrated Windows Authentication
                dbConnection.CredentialsMethodType = CredentialsMethodType.Integrated;

                // Optional description
                dbConnection.ConnectionDescription = "Integrated Windows authentication to SQL Server";

                // Save the workbook with the configured DBConnection
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("DBConnection is configured to use Integrated Windows Authentication.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while configuring the DBConnection:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
