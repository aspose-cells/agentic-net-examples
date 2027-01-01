// Title: Set the ConnectionDescription of a DBConnection after data migration with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells change DBConnection ConnectionDescription after migrating workbook | update external DB connection description in Excel using Aspose.Cells .NET | how to modify DBConnection description property in Aspose.Cells for .NET | Aspose.Cells set ConnectionDescription for OLE DB connection in C# | change DBConnection description to reflect new purpose after data migration Aspose.Cells
// Tags: Aspose.Cells set DBConnection ConnectionDescription | external data connection description C# | modify DBConnection properties Aspose.Cells | Excel OLE DB connection configuration Aspose.Cells | C# update Excel workbook external connection

using System;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace DBConnectionDescriptionUpdater
{
    // The example loads or creates an Excel workbook, accesses its ExternalConnectionCollection, adds a placeholder DBConnection, configures the OLE DB connection string, command type, and command, then updates the ConnectionDescription to describe the new purpose after migration, prints the updated description, and saves the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the workbook that will be created/updated.
            // Adjust the path as needed for your environment.
            string workbookPath = "MigratedDataWorkbook.xlsx";

            try
            {
                // Create a new workbook (or load an existing one if it already exists)
                Workbook workbook;
                if (System.IO.File.Exists(workbookPath))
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
                // The index equal to Count adds a new placeholder connection.
                DBConnection dbConnection = (DBConnection)connections[connections.Count];

                // Set essential connection properties (example OLE DB connection).
                dbConnection.ConnectionString = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=C:\\Data\\SourceDatabase.accdb;";
                dbConnection.CommandType = OLEDBCommandType.TableName;
                dbConnection.Command = "Customers";

                // *** Task: Change the Description property to reflect the new purpose after migration ***
                // The description is stored in the inherited property ConnectionDescription.
                dbConnection.ConnectionDescription = "Data migrated to new system – provides customer information for reporting.";

                // Optional: Show the updated description on console.
                Console.WriteLine("Updated DBConnection Description:");
                Console.WriteLine($"  {dbConnection.ConnectionDescription}");

                // Save the workbook with the modified connection.
                workbook.Save(workbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to: {workbookPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
