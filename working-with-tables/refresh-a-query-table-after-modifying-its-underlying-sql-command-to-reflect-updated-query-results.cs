// Title: Refresh a QueryTable after modifying its SQL command using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# refresh QueryTable after updating external connection command | How to re-execute a QueryTable with a new SQL statement in an .xlsx workbook using Aspose.Cells | C# code to change a QueryTable SQL query and refresh data with Workbook.RefreshAll | Update external connection command for a QueryTable and refresh the workbook in Aspose.Cells .NET | Refresh all external data sources after modifying a QueryTable query with Aspose.Cells
// Tags: querytable sql command update Aspose.Cells | refresh workbook external connections .NET | modify externalconnection command C# | Workbook.RefreshAll querytable example | Aspose.Cells querytable refresh workflow

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace RefreshQueryTableDemo
{
    // The example loads a workbook containing a QueryTable, accesses its ExternalConnection, replaces the original SQL command with a new query, calls Workbook.RefreshAll to re‑run the external connection, and saves the refreshed workbook to a new file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input and output workbooks.
            // Ensure that the input file exists and contains at least one QueryTable.
            const string inputFile = "QueryTableInput.xlsx";
            const string outputFile = "QueryTableRefreshed.xlsx";

            try
            {
                // Verify that the input file exists to avoid FileNotFoundException.
                if (!File.Exists(inputFile))
                {
                    Console.WriteLine($"Input file '{inputFile}' not found.");
                    return;
                }

                // Load the workbook that already contains a QueryTable.
                Workbook workbook = new Workbook(inputFile);
                Worksheet worksheet = workbook.Worksheets[0];

                // Verify that the worksheet actually has a QueryTable.
                if (worksheet.QueryTables.Count == 0)
                {
                    Console.WriteLine("No QueryTables were found in the first worksheet of the workbook.");
                    return;
                }

                // Work with the first QueryTable.
                QueryTable queryTable = worksheet.QueryTables[0];

                // Retrieve the external connection associated with the QueryTable.
                ExternalConnection extConn = queryTable.ExternalConnection;

                if (extConn == null)
                {
                    Console.WriteLine("The QueryTable does not have an associated ExternalConnection.");
                    return;
                }

                // Display the original command for reference.
                Console.WriteLine("Original SQL Command:");
                Console.WriteLine(extConn.Command ?? "<null>");

                // Modify the SQL command.
                // NOTE: The command must be compatible with the data source defined in the connection string.
                string newSql = "SELECT * FROM Employees WHERE Salary > 50000";
                extConn.Command = newSql;

                Console.WriteLine("\nUpdated SQL Command:");
                Console.WriteLine(extConn.Command);

                // Refresh the workbook to re-execute external connections (including QueryTables).
                // Aspose.Cells does not provide a direct Refresh method on QueryTable,
                // but Workbook.RefreshAll updates external data sources.
                try
                {
                    workbook.RefreshAll();
                    Console.WriteLine("\nWorkbook refreshed successfully.");
                }
                catch (Exception refreshEx)
                {
                    Console.WriteLine($"\nError while refreshing the workbook: {refreshEx.Message}");
                    return;
                }

                // Save the workbook with the refreshed data.
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved as '{outputFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
            }
        }
    }
}
