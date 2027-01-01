// Title: Add a WHERE filter clause to a DBConnection command in an Aspose.Cells workbook using C#
// Common Searches: C# Aspose.Cells add WHERE condition to external DBConnection command | modify DBConnection CommandText to filter rows in an Excel workbook with Aspose.Cells | append SQL filter to existing DBConnection in an Aspose.Cells workbook | Aspose.Cells external data connection add country filter using C# | limit rows returned by DBConnection in an Excel file via Aspose.Cells
// Tags: append WHERE clause DBConnection Aspose.Cells | modify DBConnection command C# | filter external data connection Excel Aspose.Cells | limit rows SQL command Aspose.Cells workbook | update DBConnection CommandText C# | add SQL filter to Excel data connection

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace AsposeCellsDbConnectionFilterDemo
{
    // The example loads or creates an Excel workbook, retrieves the first DBConnection (or creates one), constructs a SQL command that adds a WHERE clause (or appends an AND if a WHERE already exists) to restrict rows by a specified condition, assigns the new command back to the DBConnection, and saves the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputFile = "input.xlsx";
            const string outputFile = "output.xlsx";

            Workbook workbook = null;

            // Load existing workbook or create a new one
            try
            {
                if (File.Exists(inputFile))
                {
                    workbook = new Workbook(inputFile);
                    Console.WriteLine($"Loaded workbook \"{inputFile}\" successfully.");
                }
                else
                {
                    Console.WriteLine($"File \"{inputFile}\" not found. Creating a new workbook.");
                    workbook = new Workbook();
                    workbook.Worksheets.Add("Sheet1");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading workbook: {ex.Message}");
                Console.WriteLine("Creating a new workbook instead.");
                workbook = new Workbook();
                workbook.Worksheets.Add("Sheet1");
            }

            // Access external data connections
            ExternalConnectionCollection connections = workbook.DataConnections;

            // Find first DBConnection, if any
            DBConnection dbConn = null;
            foreach (ExternalConnection conn in connections)
            {
                if (conn is DBConnection dbConnection)
                {
                    dbConn = dbConnection;
                    break;
                }
            }

            // If no DBConnection exists, create a new one using the collection indexer
            if (dbConn == null)
            {
                Console.WriteLine("No existing DBConnection found. Adding a new DBConnection.");
                try
                {
                    // Accessing the collection at index Count creates a new DBConnection instance
                    dbConn = (DBConnection)connections[connections.Count];
                    dbConn.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=sample.mdb;";
                    dbConn.CommandType = OLEDBCommandType.SqlStatement;
                    dbConn.Command = "SELECT * FROM Customers";

                    Console.WriteLine($"Created DBConnection with initial command: {dbConn.Command}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to create DBConnection: {ex.Message}");
                    return;
                }
            }
            else
            {
                Console.WriteLine($"Found existing DBConnection. Current command: {dbConn.Command}");
            }

            // Define filter clause
            const string filterClause = "Country = 'USA'";

            // Build modified command
            string originalCommand = dbConn.Command ?? string.Empty;
            string modifiedCommand;

            if (originalCommand.IndexOf("WHERE", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                modifiedCommand = $"{originalCommand} AND {filterClause}";
            }
            else
            {
                string trimmed = originalCommand.TrimEnd().TrimEnd(';');
                modifiedCommand = $"{trimmed} WHERE {filterClause}";
            }

            // Apply modified command
            dbConn.Command = modifiedCommand;
            Console.WriteLine($"Updated DBConnection command to: {dbConn.Command}");

            // Save workbook
            try
            {
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully as \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}
