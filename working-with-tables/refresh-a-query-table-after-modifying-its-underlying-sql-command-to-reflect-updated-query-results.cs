// Title: Refresh an Excel query table after updating its SQL command with Aspose.Cells for .NET (C#)
// Common Searches: c# change sql command of an Excel query table using Aspose.Cells and refresh data | asp.net refresh query table after modifying external connection command Aspose.Cells | how to programmatically refresh Excel query tables with new SQL in Aspose.Cells | using Workbook.RefreshAll to update query table results after SQL change in C# | example of updating ExternalConnection command and refreshing query table in Aspose.Cells
// Tags: update query table SQL command Aspose.Cells | refresh query table results C# | Workbook.RefreshAll external connections | modify ExternalConnection command Excel | save refreshed workbook Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace RefreshQueryTableDemo
{
    // The sample loads an existing workbook, checks for a query table, updates the SQL command of its ExternalConnection, calls Workbook.RefreshAll to re‑run the query, and saves the workbook with the refreshed data.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "InputWithQueryTable.xlsx";
            const string outputPath = "OutputRefreshed.xlsx";

            // Ensure the input workbook exists to avoid FileNotFoundException.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file '{inputPath}' not found.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);
                Worksheet worksheet = workbook.Worksheets[0];

                // Verify that the worksheet contains at least one query table.
                if (worksheet.QueryTables.Count == 0)
                {
                    Console.WriteLine("No query tables found in the worksheet.");
                    return;
                }

                // Get the first query table.
                QueryTable queryTable = worksheet.QueryTables[0];

                // Display current information.
                Console.WriteLine($"Original Query Table Name: {queryTable.Name}");
                Console.WriteLine($"Original Result Range: {queryTable.ResultRange.Address}");
                Console.WriteLine($"Original Command: {queryTable.ExternalConnection?.Command}");

                // Modify the underlying SQL command.
                ExternalConnection extConn = queryTable.ExternalConnection;
                if (extConn == null)
                {
                    Console.WriteLine("The query table does not have an associated external connection.");
                    return;
                }

                string newSql = "SELECT Id, Name, Price FROM Products WHERE Price > 50";
                extConn.Command = newSql;
                Console.WriteLine($"Updated Command: {extConn.Command}");

                // Refresh all external data connections (including query tables).
                workbook.RefreshAll();

                // After refresh, the result range may have changed.
                Console.WriteLine($"New Result Range after refresh: {queryTable.ResultRange.Address}");

                // Save the workbook with the refreshed data.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine($"StackTrace: {ex.StackTrace}");
            }
        }
    }
}
