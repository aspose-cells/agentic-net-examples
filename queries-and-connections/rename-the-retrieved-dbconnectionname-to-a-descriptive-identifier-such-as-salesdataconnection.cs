// Title: Renaming an Aspose.Cells DBConnection to a custom identifier (e.g., SalesDataConnection) in C#
// Common Searches: C# code to change the name of a DBConnection in an Aspose.Cells workbook | set a custom identifier for an external data connection using Aspose.Cells | how to give a meaningful name to a DBConnection added to a workbook | persist renamed DBConnection when saving an Excel file with Aspose.Cells | using FormatterServices to create a DBConnection and assign a custom name in C#
// Tags: Aspose.Cells custom DBConnection identifier | external data connection naming in Excel C# | save workbook with updated data connection name | FormatterServices uninitialized DBConnection creation | assign DBConnection.Name property Aspose.Cells | C# modify DBConnection name in workbook

using System;
using System.Collections.Generic;
using System.Runtime.Serialization;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace AsposeCellsRenameConnection
{
    // The example demonstrates how to create a Workbook, obtain an uninitialized DBConnection via FormatterServices, configure its connection string and command, add it to the workbook's DataConnections collection, display the default connection name, assign a custom name such as "SalesDataConnection", verify the rename by iterating through the connections, and finally save the workbook so the new connection name is persisted.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook (or load an existing one if you have it)
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();

                // ---------------------------------------------------------------
                // 2. Create a DBConnection instance.
                //    DBConnection does not expose a public constructor, so we use
                //    FormatterServices to obtain an uninitialized object.
                // ---------------------------------------------------------------
                DBConnection dbConnection = (DBConnection)FormatterServices.GetUninitializedObject(typeof(DBConnection));

                // ---------------------------------------------------------------
                // 3. Configure the connection (example uses a local Access DB)
                // ---------------------------------------------------------------
                dbConnection.ConnectionString = @"Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\Data\SampleDatabase.mdb;";
                dbConnection.CommandType = OLEDBCommandType.TableName;
                dbConnection.Command = "Customers";

                // ---------------------------------------------------------------
                // 4. Add the connection to the workbook's DataConnections collection.
                //    ExternalConnectionCollection implements IList<ExternalConnection>.
                // ---------------------------------------------------------------
                IList<ExternalConnection> connections = (IList<ExternalConnection>)workbook.DataConnections;
                connections.Add(dbConnection);

                // ---------------------------------------------------------------
                // 5. The connection now has a default name (e.g., "Connection1").
                //    Rename it to a more descriptive identifier.
                // ---------------------------------------------------------------
                Console.WriteLine($"Original connection name: {dbConnection.Name}");

                // The Name property is inherited from ExternalConnection.
                dbConnection.Name = "SalesDataConnection";

                Console.WriteLine($"Renamed connection name: {dbConnection.Name}");

                // ---------------------------------------------------------------
                // 6. (Optional) Verify that the workbook reflects the new name.
                // ---------------------------------------------------------------
                for (int i = 0; i < workbook.DataConnections.Count; i++)
                {
                    ExternalConnection conn = workbook.DataConnections[i];
                    Console.WriteLine($"Connection #{i + 1}: Name = {conn.Name}, Type = {conn.ClassType}");
                }

                // ---------------------------------------------------------------
                // 7. Save the workbook to demonstrate that the connection is persisted.
                // ---------------------------------------------------------------
                string outputPath = "RenamedConnectionDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
