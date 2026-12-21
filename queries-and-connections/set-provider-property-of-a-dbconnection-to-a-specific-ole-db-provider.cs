// Title: Set the OLE DB provider for a DBConnection in Aspose.Cells using C#
// Common Searches: Aspose.Cells C# set Provider=Microsoft.ACE.OLEDB.12.0 in DBConnection | Configure external DBConnection ConnectionString for Access database in Aspose.Cells | C# Aspose.Cells add DBConnection with SQL statement and OLE DB provider | Save workbook with external Access data connection using Aspose.Cells | How to specify CommandType SqlStatement for DBConnection in Aspose.Cells
// Tags: set OLE DB provider Aspose.Cells DBConnection | Aspose.Cells DBConnection ConnectionString Access | configure CommandType SqlStatement Aspose.Cells | save workbook with external data connection Aspose.Cells | C# external connections API Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace AsposeCellsDbConnectionDemo
{
    // Creates a new Workbook, obtains the ExternalConnectionCollection, adds an uninitialized DBConnection, sets its ConnectionString to use the Microsoft.ACE.OLEDB.12.0 provider, defines the CommandType as SqlStatement, assigns a SQL query, and saves the workbook containing the configured DBConnection to an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output workbook
            const string outputPath = "DbConnectionProviderDemo.xlsx";

            try
            {
                // Create a new empty workbook
                Workbook workbook = new Workbook();

                // Access the external connections collection
                ExternalConnectionCollection connections = workbook.DataConnections;

                // Obtain a new DBConnection instance from the collection (uninitialized object)
                DBConnection dbConnection = (DBConnection)connections[connections.Count];

                // Set the OLE DB provider via the ConnectionString.
                // Adjust the Data Source path as needed.
                dbConnection.ConnectionString =
                    "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=C:\\Data\\Sample.accdb;Persist Security Info=False;";

                // Specify that the command is a SQL statement.
                dbConnection.CommandType = OLEDBCommandType.SqlStatement;

                // Example SQL command to retrieve data.
                dbConnection.Command = "SELECT * FROM Customers";

                // Optional: display the configured properties
                Console.WriteLine("DBConnection created with the following settings:");
                Console.WriteLine($"  Provider (via ConnectionString): {dbConnection.ConnectionString}");
                Console.WriteLine($"  CommandType: {dbConnection.CommandType}");
                Console.WriteLine($"  Command: {dbConnection.Command}");

                // Save the workbook containing the DBConnection definition.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing.
                Console.WriteLine("An error occurred while configuring the DBConnection:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
