// Title: How to change the SQL command text of an external DBConnection for a PivotTable using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# update external DBConnection command text for an existing PivotTable | change pivot table data source query in an Excel workbook with Aspose.Cells .NET | refresh PivotTable after modifying OLE DB connection command in Aspose.Cells | set new SELECT statement for DBConnection used by a PivotTable in Aspose.Cells | C# code to modify external connection command and recalculate PivotTable in Excel file
// Tags: update DBConnection command Aspose.Cells | pivot table external connection refresh .NET | modify external data source query Excel Aspose | change OLE DB command text for pivot Aspose | recalculate pivot after connection edit C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.ExternalConnections;

namespace UpdatePivotExternalConnection
{
    // The example loads a workbook, locates the first PivotTable and its associated DBConnection, updates the DBConnection's Command property with a new SQL SELECT statement, refreshes and recalculates the PivotTable to reflect the new data source, and saves the workbook with the modified external connection.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputFile = "PivotWithExternalConnection.xlsx";
            const string outputFile = "PivotWithExternalConnection_Updated.xlsx";

            // Verify that the input workbook exists.
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Error: Input file \"{inputFile}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook that contains the PivotTable.
                Workbook workbook = new Workbook(inputFile);

                // Assume the PivotTable to modify is on the first worksheet.
                Worksheet sheet = workbook.Worksheets[0];

                if (sheet.PivotTables.Count == 0)
                {
                    Console.WriteLine("The worksheet does not contain any PivotTables.");
                    return;
                }

                // Get the first PivotTable.
                PivotTable pivot = sheet.PivotTables[0];

                // Ensure the workbook has at least one external data connection.
                if (workbook.DataConnections.Count == 0)
                {
                    Console.WriteLine("The workbook does not contain any external data connections.");
                    return;
                }

                // Find the first DBConnection (OLE DB / ODBC) in the collection.
                DBConnection dbConn = null;
                foreach (ExternalConnection conn in workbook.DataConnections)
                {
                    if (conn is DBConnection db)
                    {
                        dbConn = db;
                        break;
                    }
                }

                if (dbConn == null)
                {
                    Console.WriteLine("No DBConnection found in the workbook's data connections.");
                    return;
                }

                // Display original command information.
                Console.WriteLine($"Original Command Text: {dbConn.Command}");
                Console.WriteLine($"Original Command Type: {dbConn.CommandType}");

                // ---- UPDATE SECTION ----
                // Set the new command text – e.g., change the source table.
                string newCommandText = "SELECT * FROM NewTable"; // Adjust as needed.
                dbConn.Command = newCommandText;

                // Optionally, you can set the command type if required.
                // dbConn.CommandType = OLEDBCommandType.Query; // Example

                Console.WriteLine($"Updated Command Text: {dbConn.Command}");
                Console.WriteLine($"Updated Command Type: {dbConn.CommandType}");

                // Refresh the PivotTable so it pulls data using the new command.
                pivot.RefreshData();
                pivot.CalculateData();

                // Save the modified workbook.
                workbook.Save(outputFile);
                Console.WriteLine($"Workbook saved as \"{outputFile}\" with the updated external connection.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
