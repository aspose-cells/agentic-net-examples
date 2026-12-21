// Title: Configure Aspose.Cells DBConnection to use a stored procedure and set the command name in C#
// Common Searches: Aspose.Cells set DBConnection CommandType to stored procedure in C# | Assign stored procedure name to a DBConnection using Aspose.Cells .NET | Use OLEDBCommandType.SqlStatement for stored procedures with Aspose.Cells workbook | Persist SQL Server stored procedure connection in an Excel file via Aspose.Cells | Create and save an Excel DBConnection that executes a stored procedure in C#
// Tags: Aspose.Cells DBConnection stored procedure | OLEDBCommandType SqlStatement Aspose.Cells | C# configure Excel data connection for stored procedure | save workbook with DBConnection Aspose.Cells | Excel OLE DB connection using Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace AsposeCellsDBConnectionDemo
{
    // The example demonstrates how to create an in‑memory Workbook, add a DBConnection, set its ConnectionString to a SQL Server OLE DB source, assign OLEDBCommandType.SqlStatement as the CommandType, specify the stored procedure call via the Command property (e.g., "EXEC usp_GetCustomerOrders"), give the connection a friendly name, and save the workbook so the connection details are persisted in the resulting Excel file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (in-memory)
                Workbook workbook = new Workbook();

                // Add a new DBConnection to the collection (index == Count creates a new one)
                DBConnection dbConnection = (DBConnection)workbook.DataConnections[workbook.DataConnections.Count];

                // Set the connection string to point to the target database.
                dbConnection.ConnectionString = "Provider=SQLOLEDB;Data Source=MyServer;Initial Catalog=MyDatabase;Integrated Security=SSPI;";

                // Use SqlStatement as the closest command type for a stored procedure.
                dbConnection.CommandType = OLEDBCommandType.SqlStatement;

                // Assign the stored procedure name (prefix with EXEC if required).
                dbConnection.Command = "EXEC usp_GetCustomerOrders";

                // Optional friendly name for identification.
                dbConnection.Name = "CustomerOrdersConnection";

                // Output the configured values to the console for verification.
                Console.WriteLine("DBConnection configured:");
                Console.WriteLine($"  Name            : {dbConnection.Name}");
                Console.WriteLine($"  ConnectionString: {dbConnection.ConnectionString}");
                Console.WriteLine($"  CommandType     : {dbConnection.CommandType}");
                Console.WriteLine($"  Command (SP)    : {dbConnection.Command}");

                // Save the workbook – the connection information is persisted inside the file.
                string outputPath = "DBConnection_StoredProcedure.xlsx";

                // Ensure the output directory exists.
                string directory = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
