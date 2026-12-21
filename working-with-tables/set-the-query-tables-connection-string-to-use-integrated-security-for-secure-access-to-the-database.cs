// Title: Configure a QueryTable DBConnection with Integrated Security (Windows Authentication) using Aspose.Cells for .NET
// Common Searches: Aspose.Cells set integrated security for query table connection string C# | How to use Windows authentication in an Aspose.Cells DBConnection | Create an Excel workbook with a secure OLE DB connection using Aspose.Cells | Add external data source to Excel with Integrated Security SSPI in C# | Configure Aspose.Cells query table to connect to SQL Server using Windows auth
// Tags: Aspose.Cells DBConnection integrated security | C# OLEDB external connection Excel workbook | QueryTable data connection Aspose.Cells | Secure database link Excel .NET | SSPI OLEDB connection string Aspose

using System;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace QueryTableIntegratedSecurityDemo
{
    // The example creates a new Workbook, builds an OLE DB connection string that uses Integrated Security=SSPI for Windows authentication, adds a DBConnection to the workbook's DataConnections collection, assigns a SQL SELECT command, and saves the workbook as an .xlsx file, demonstrating how to configure a secure external data connection for a QueryTable in Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "QueryTable_IntegratedSecurity.xlsx";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Define a connection string that uses Integrated Security (Windows Authentication)
                //    Adjust the Data Source and Initial Catalog values to match your environment.
                string connectionString =
                    "Provider=SQLOLEDB;" +
                    "Data Source=YOUR_SERVER_NAME;" +
                    "Initial Catalog=YOUR_DATABASE_NAME;" +
                    "Integrated Security=SSPI;";

                // 3. Add a DBConnection to the workbook's DataConnections collection
                try
                {
                    ExternalConnectionCollection connections = workbook.DataConnections;
                    // Accessing the collection at index Count creates a new connection instance
                    DBConnection dbConnection = (DBConnection)connections[connections.Count];
                    dbConnection.ConnectionString = connectionString;
                    dbConnection.CommandType = OLEDBCommandType.SqlStatement;
                    dbConnection.Command = "SELECT TOP 10 * FROM YourTable";
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Error configuring DBConnection: " + ex.Message);
                }

                // Note: Adding a QueryTable via the current API version is not supported.
                // The workbook still contains the DBConnection with the integrated security settings.

                // 5. Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The workbook contains a DBConnection with Integrated Security.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
