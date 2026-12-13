// Title: Changing the command text of a PivotTable external DB connection with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# update command text of a PivotTable external DB connection | how to change the source table of a PivotTable using Aspose.Cells .NET | refresh PivotTables after modifying external DB connection in Aspose.Cells | programmatically update DBConnection command for PivotTable in C#
// Tags: Aspose.Cells modify DBConnection command | PivotTable external connection command update | Recalculate PivotTable after external connection change | C# change PivotTable source table with Aspose.Cells | Save workbook after pivot refresh using Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;
using Aspose.Cells.Pivot;

namespace UpdatePivotExternalConnection
{
    // The example loads a workbook, finds the first DBConnection in its DataConnections collection, replaces its Command property with a new command text supplied via command‑line arguments, refreshes and recalculates all PivotTables to apply the change, and saves the updated workbook to a new file.
    class Program
    {
        /// <param name="args">
        /// args[0] - Path to the source workbook (e.g., "input.xlsx")
        /// args[1] - Path to the destination workbook (e.g., "output.xlsx")
        /// args[2] - New command text (e.g., "SELECT * FROM NewTable" or just "NewTable")
        /// </param>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 3)
            {
                Console.WriteLine("Usage: UpdatePivotExternalConnection <source.xlsx> <dest.xlsx> <new command text>");
                return;
            }

            string sourcePath = args[0];
            string destPath = args[1];
            string newCommandText = args[2];

            try
            {
                // Load the workbook that contains the PivotTable
                Workbook workbook = new Workbook(sourcePath);

                // ------------------------------------------------------------
                // 1. Locate the external DB connection used by the PivotTable.
                // ------------------------------------------------------------
                // Aspose.Cells stores external connections in Workbook.DataConnections.
                // We will search for the first DBConnection instance.
                DBConnection dbConnection = null;
                foreach (ExternalConnection conn in workbook.DataConnections)
                {
                    if (conn is DBConnection dbConn)
                    {
                        dbConnection = dbConn;
                        break; // Assume the first DBConnection is the one we need.
                    }
                }

                if (dbConnection == null)
                {
                    Console.WriteLine("No DBConnection found in the workbook. Cannot update command text.");
                    return;
                }

                // ------------------------------------------------------------
                // 2. Update the command text.
                // ------------------------------------------------------------
                // The Command property holds the SQL statement, table name, or cube name
                // depending on the CommandType. We keep the existing CommandType.
                Console.WriteLine($"Original CommandType : {dbConnection.CommandType}");
                Console.WriteLine($"Original Command     : {dbConnection.Command}");

                dbConnection.Command = newCommandText;

                Console.WriteLine($"Updated Command      : {dbConnection.Command}");

                // ------------------------------------------------------------
                // 3. Refresh all PivotTables so they pick up the new command.
                // ------------------------------------------------------------
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    PivotTableCollection pivots = sheet.PivotTables;
                    for (int i = 0; i < pivots.Count; i++)
                    {
                        PivotTable pivot = pivots[i];
                        // RefreshData pulls data from the underlying connection.
                        pivot.RefreshData();
                        // Recalculate the pivot after data refresh.
                        pivot.CalculateData();
                        Console.WriteLine($"PivotTable \"{pivot.Name}\" refreshed on sheet \"{sheet.Name}\".");
                    }
                }

                // ------------------------------------------------------------
                // 4. Save the modified workbook.
                // ------------------------------------------------------------
                workbook.Save(destPath);
                Console.WriteLine($"Workbook saved successfully to \"{destPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while updating the PivotTable external connection:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
