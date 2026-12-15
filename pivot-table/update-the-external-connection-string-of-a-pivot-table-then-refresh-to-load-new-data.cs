// Title: Change the external connection string of an Excel pivot table and refresh it with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells update pivot table external data source connection string | How to refresh an Excel pivot table after changing its external connection using Aspose.Cells | Set new OLEDB connection string for a pivot table in Aspose.Cells .NET | Aspose.Cells GetSourceDataConnections modify connection string example | Refresh pivot cache after updating external connection in a C# workbook
// Tags: Aspose.Cells pivot table external connection | update pivot table data source connection C# | refresh pivot cache Aspose.Cells | set OLEDB connection string Excel pivot Aspose | GetSourceDataConnections method Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.ExternalConnections;

namespace UpdatePivotExternalConnection
{
    // The sample loads a workbook containing a pivot table linked to an external data source, retrieves the pivot's ExternalConnection objects, replaces the connection string with a new OLEDB string, refreshes and recalculates the pivot table to pull data from the new source, and saves the updated workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the workbook that already contains a pivot table linked to an external data source.
            // Replace this with the actual file you want to work with.
            const string inputFile = "PivotWithExternalConnection.xlsx";

            // Path where the updated workbook will be saved.
            const string outputFile = "PivotWithExternalConnection_Updated.xlsx";

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputFile);

                // Assume the pivot table is on the first worksheet.
                Worksheet sheet = workbook.Worksheets[0];

                if (sheet.PivotTables.Count == 0)
                {
                    Console.WriteLine("No pivot tables found in the first worksheet.");
                    return;
                }

                // Get the first pivot table.
                PivotTable pivot = sheet.PivotTables[0];
                Console.WriteLine($"Pivot Table Name: {pivot.Name}");

                // Retrieve the external connections that the pivot table uses.
                // The GetSourceDataConnections method returns an array of ExternalConnection objects.
                ExternalConnection[] sourceConnections = pivot.GetSourceDataConnections();

                if (sourceConnections == null || sourceConnections.Length == 0)
                {
                    Console.WriteLine("The pivot table does not have any external data connections.");
                    return;
                }

                // For demonstration we work with the first connection.
                ExternalConnection connection = sourceConnections[0];

                Console.WriteLine($"Original Connection String: {connection.ConnectionString}");

                // Update the connection string to point to the new data source.
                // Replace the string below with a valid connection string for your environment.
                string newConnectionString = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=NewDataSource.xlsx;Extended Properties=\"Excel 12.0 Xml;HDR=YES\";";
                connection.ConnectionString = newConnectionString;

                Console.WriteLine($"Updated Connection String: {connection.ConnectionString}");

                // Refresh the pivot table so it pulls data from the new connection.
                pivot.RefreshData();

                // Recalculate the pivot table values after the refresh.
                pivot.CalculateData();

                // Save the workbook with the updated connection.
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
