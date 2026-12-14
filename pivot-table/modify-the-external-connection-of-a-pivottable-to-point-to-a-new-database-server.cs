// Title: Change the external DB connection string of a PivotTable and refresh its cache using Aspose.Cells for .NET (C#)
// Common Searches: aspnet change pivot table external database connection string with Aspose.Cells | c# programmatically update PivotTable DBConnection string and refresh cache | how to modify external data source of a PivotTable using Aspose.Cells library | Aspose.Cells refresh pivot cache after changing connection string in C# | update first pivot table external connection in existing workbook using Aspose.Cells
// Tags: Aspose.Cells update pivot external DBConnection | C# change pivot table data source connection | Aspose.Cells save workbook with new connection string | modify external connection of pivot table .NET | pivot table source data connection Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.ExternalConnections;

namespace PivotExternalConnectionUpdater
{
    // The example loads a workbook, accesses the first worksheet's first PivotTable, retrieves its external data connections, replaces the DBConnection (or generic ExternalConnection) string with a new value supplied via command line, refreshes the PivotCache, recalculates the PivotTable, and saves the workbook to the specified output path.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length != 3)
            {
                Console.WriteLine("Incorrect number of arguments.");
                Console.WriteLine("Usage: PivotExternalConnectionUpdater.exe <inputWorkbookPath> <outputWorkbookPath> <newConnectionString>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];
            string newConnectionString = args[2];

            // Verify that the input file exists before attempting to load it
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            try
            {
                // Load the workbook that contains the PivotTable with an external connection
                Workbook workbook = new Workbook(inputPath);

                // Assume the PivotTable is on the first worksheet (adjust if needed)
                Worksheet sheet = workbook.Worksheets[0];
                if (sheet.PivotTables.Count == 0)
                {
                    Console.WriteLine("No PivotTables found on the first worksheet.");
                    return;
                }

                // Get the first PivotTable
                PivotTable pivot = sheet.PivotTables[0];

                // Retrieve the array of source data connections used by this PivotTable
                ExternalConnection[] connections = pivot.GetSourceDataConnections();

                if (connections == null || connections.Length == 0)
                {
                    Console.WriteLine("PivotTable does not have any external data connections.");
                    return;
                }

                // For simplicity, modify the first connection in the array
                ExternalConnection extConn = connections[0];

                // Most external DB connections are of type DBConnection.
                // Cast to DBConnection to access DB‑specific properties.
                if (extConn is DBConnection dbConn)
                {
                    Console.WriteLine($"Original Connection String: {dbConn.ConnectionString}");
                    dbConn.ConnectionString = newConnectionString;
                    Console.WriteLine($"Updated Connection String: {dbConn.ConnectionString}");
                }
                else
                {
                    // If it's not a DBConnection, attempt to set the generic ConnectionString property
                    Console.WriteLine($"Connection is of type {extConn.GetType().FullName}. Attempting generic update.");
                    extConn.ConnectionString = newConnectionString;
                }

                // Refresh the PivotCache so the PivotTable pulls data from the new source
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while updating the PivotTable external connection:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
