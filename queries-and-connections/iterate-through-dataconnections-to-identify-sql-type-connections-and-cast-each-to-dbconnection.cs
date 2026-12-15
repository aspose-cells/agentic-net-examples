// Title: Loop through a workbook’s DataConnections and detect SQL DBConnection objects using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells enumerate DataConnections and check for DBConnection type | How to determine if an Excel external connection is a SQL DBConnection with Aspose.Cells | Retrieve connection string from DBConnection in Aspose.Cells ExternalConnectionCollection | Identify non‑SQL external connections in a workbook using Aspose.Cells for .NET
// Tags: Aspose.Cells enumerate DataConnections | detect DBConnection type Aspose.Cells | read DBConnection properties C# | SQL external connection Aspose.Cells | filter non‑SQL connections workbook

using System;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace DataConnectionInspector
{
    // The example loads a workbook, accesses its DataConnections collection, iterates each ExternalConnection, checks whether it is a DBConnection (SQL/ODBC/OLE DB), and prints DBConnection details such as connection string, command type, and command while reporting non‑SQL connections.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: DataConnectionInspector <path-to-workbook>");
                return;
            }

            string workbookPath = args[0];

            // Load the workbook
            Workbook workbook;
            try
            {
                workbook = new Workbook(workbookPath);
                Console.WriteLine($"Workbook loaded successfully: {workbookPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook. Error: {ex.Message}");
                return;
            }

            // Access the DataConnections collection
            ExternalConnectionCollection connections = workbook.DataConnections;
            Console.WriteLine($"Total data connections found: {connections.Count}");

            // Iterate through each connection
            for (int i = 0; i < connections.Count; i++)
            {
                ExternalConnection conn = connections[i];
                Console.WriteLine($"\nConnection #{i + 1}");
                Console.WriteLine($"Name: {conn.Name}");
                Console.WriteLine($"Class Type: {conn.ClassType}");

                // Identify SQL‑type connections by checking if the connection is a DBConnection
                if (conn is DBConnection dbConn)
                {
                    Console.WriteLine("-> This is a DBConnection (SQL/ODBC/OLE DB).");

                    // Display key DBConnection properties
                    Console.WriteLine($"Connection String: {dbConn.ConnectionString}");
                    Console.WriteLine($"Command Type: {dbConn.CommandType}");
                    Console.WriteLine($"Command: {dbConn.Command}");

                    // Example of using the cast object – you could modify properties here if needed
                    // dbConn.Command = "SELECT * FROM MyTable";
                }
                else
                {
                    Console.WriteLine("-> Not a DBConnection (non‑SQL external connection).");
                }
            }

            // Optionally, save the workbook if any modifications were made
            // workbook.Save("Modified_" + System.IO.Path.GetFileName(workbookPath));

            Console.WriteLine("\nProcessing completed.");
        }
    }
}
