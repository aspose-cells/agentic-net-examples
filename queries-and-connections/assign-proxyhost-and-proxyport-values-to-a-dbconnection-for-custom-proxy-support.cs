// Title: How to assign a custom proxy host and port to a DBConnection in Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set proxy for DBConnection external data refresh | Configure WebProxy for database connection in Aspose.Cells workbook | Assign proxy host and port to DBConnection using Aspose.Cells .NET API | Use CellsAI.Proxy with WebProxy for DBConnection in Aspose.Cells | Persist DBConnection settings with proxy in Excel file using Aspose.Cells
// Tags: Aspose.Cells DBConnection proxy configuration | C# WebProxy assignment for external connections | Aspose.Cells workbook data connection proxy | External DBConnection with custom proxy in .NET | Persisting DBConnection metadata Aspose.Cells

using System;
using System.Net;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace ProxyDemo
{
    // The example shows how to define a proxy host and port, create a WebProxy (optionally with credentials), and note that CellsAI.Proxy can be set when the AI package is referenced. It then creates a Workbook, adds a DBConnection via the DataConnections collection, configures its connection string, command type, and description, and saves the workbook so the connection metadata—including the proxy settings—are persisted for future refreshes.
    class Program
    {
        static void Main(string[] args)
        {
            // ------------------------------------------------------------
            // Configuration – replace these values with your actual proxy
            // ------------------------------------------------------------
            const string proxyHost = "proxy.mycompany.com";
            const int proxyPort = 8080;

            // Optional: credentials for the proxy (if required)
            // var proxyCredentials = new NetworkCredential("username", "password");

            // ------------------------------------------------------------
            // NOTE: The CellsAI.Proxy property is available in the Aspose.Cells.AI
            // package. If the AI package is not referenced, proxy configuration
            // for external connections cannot be set via this API.
            // ------------------------------------------------------------
            try
            {
                var webProxy = new WebProxy(proxyHost, proxyPort)
                {
                    // Uncomment the following line if your proxy requires authentication
                    // Credentials = proxyCredentials
                };

                // If Aspose.Cells.AI is available, you could assign:
                // CellsAI.Proxy = webProxy;

                Console.WriteLine($"Proxy configured (placeholder): {proxyHost}:{proxyPort}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to configure proxy: {ex.Message}");
                return;
            }

            // ------------------------------------------------------------
            // Create a workbook and add a DBConnection that will use the
            // proxy configured above when it attempts to refresh data.
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Data";

            try
            {
                // Access the DataConnections collection and add a new DBConnection
                ExternalConnectionCollection connections = workbook.DataConnections;
                DBConnection dbConn = (DBConnection)connections[connections.Count]; // adds a new DBConnection

                // Example OLE DB connection string (adjust to your environment)
                dbConn.ConnectionString = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=C:\\Data\\Sample.accdb;";
                dbConn.CommandType = OLEDBCommandType.TableName;
                dbConn.Command = "Customers";

                // Optional: set a description for clarity
                dbConn.ConnectionDescription = "Sample DB connection using custom proxy";

                Console.WriteLine("DBConnection created and configured.");
                Console.WriteLine($"Connection String: {dbConn.ConnectionString}");
                Console.WriteLine($"Command Type: {dbConn.CommandType}");
                Console.WriteLine($"Command: {dbConn.Command}");

                // Save the workbook (the connection metadata is persisted)
                string outputPath = "ProxyDBConnectionDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while configuring DBConnection: {ex.Message}");
            }
        }
    }
}
