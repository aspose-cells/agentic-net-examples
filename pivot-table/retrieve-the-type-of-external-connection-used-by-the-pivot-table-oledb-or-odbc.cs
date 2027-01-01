using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.ExternalConnections;

namespace RetrievePivotExternalConnectionType
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the workbook that contains a pivot table with an external connection.
            string workbookPath = "PivotWithExternalConnection.xlsx";

            // Verify that the workbook file exists before attempting to load it.
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: The file \"{workbookPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);

                // Assume the first worksheet contains the pivot table.
                Worksheet worksheet = workbook.Worksheets[0];

                if (worksheet.PivotTables.Count == 0)
                {
                    Console.WriteLine("No pivot tables found in the first worksheet.");
                    return;
                }

                // Get the first pivot table.
                PivotTable pivot = worksheet.PivotTables[0];

                // Try the recommended API first: GetSourceDataConnections().
                ExternalConnection externalConnection = null;
                try
                {
                    ExternalConnection[] connections = pivot.GetSourceDataConnections();
                    if (connections != null && connections.Length > 0)
                    {
                        externalConnection = connections[0];
                    }
                }
                catch (Exception ex)
                {
                    // If the method is not available (older version) fall back to the obsolete property.
                    Console.WriteLine("GetSourceDataConnections() not available or failed: " + ex.Message);
                }

                // Fallback to the obsolete property if needed.
                if (externalConnection == null)
                {
#pragma warning disable 618 // Suppress obsolete warning for demonstration purposes.
                    externalConnection = pivot.ExternalConnectionDataSource;
#pragma warning restore 618
                }

                if (externalConnection == null)
                {
                    Console.WriteLine("The pivot table does not have an external connection.");
                    return;
                }

                // Determine the type of external connection.
                // Use ToString() to obtain a readable description without relying on specific enum members.
                string connectionTypeDescription = externalConnection.ClassType.ToString();

                Console.WriteLine($"Pivot Table Name: {pivot.Name}");
                Console.WriteLine($"External Connection Name: {externalConnection.Name}");
                Console.WriteLine($"External Connection Type: {connectionTypeDescription}");

                // Optionally, display additional useful information.
                Console.WriteLine($"Connection String: {externalConnection.ConnectionString}");
                Console.WriteLine($"Command Type: {externalConnection.CommandType}");
                Console.WriteLine($"Command: {externalConnection.Command}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}