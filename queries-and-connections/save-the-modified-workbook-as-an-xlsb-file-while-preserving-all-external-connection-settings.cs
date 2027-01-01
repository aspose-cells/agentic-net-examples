// Title: Save a workbook as XLSB while retaining external DB connections using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells save workbook to XLSB preserving data connections | How to export an Excel file with external DBConnection to binary format using Aspose.Cells | Aspose.Cells XlsbSaveOptions keep external connections in .NET | Add a DBConnection to a workbook and save as .xlsb with Aspose.Cells | Preserve external data connections when converting XLSX to XLSB in C#
// Tags: XlsbSaveOptions external data connection handling | Aspose.Cells DBConnection configuration C# | binary workbook export with data connections | preserve external DB connections during XLSB save | Aspose.Cells workbook conversion to XLSB

using System;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace AsposeCellsXlsbSaveDemo
{
    // The example loads or creates an Excel workbook, adds a DBConnection to its DataConnections collection, configures the connection, inserts a summary sheet with a formula, and saves the file as an XLSB using XlsbSaveOptions that retain all external connection settings.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output files
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsb";

            try
            {
                Workbook workbook;

                // Load an existing workbook if it exists; otherwise create a new one
                if (System.IO.File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine("Input file not found. Creating a new workbook with sample data.");
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "SampleData";
                    ws.Cells["A1"].PutValue("ID");
                    ws.Cells["B1"].PutValue("Name");
                    ws.Cells["A2"].PutValue(1);
                    ws.Cells["B2"].PutValue("Alice");
                    ws.Cells["A3"].PutValue(2);
                    ws.Cells["B3"].PutValue("Bob");
                }

                // ------------------------------------------------------------
                // Ensure external connections are present and configured
                // ------------------------------------------------------------
                // The ExternalConnectionCollection allows adding a new DBConnection
                // by accessing the element at the current Count index (which creates a new slot).
                ExternalConnectionCollection connections = workbook.DataConnections;
                DBConnection dbConn = (DBConnection)connections[connections.Count];

                // Configure the DB connection (example using Microsoft Access; adjust as needed)
                dbConn.ConnectionString = @"Provider=Microsoft.ACE.OLEDB.12.0;Data Source=SampleDatabase.accdb;";
                dbConn.CommandType = OLEDBCommandType.TableName;
                dbConn.Command = "Customers";
                dbConn.BackgroundRefresh = true;
                dbConn.ConnectionDescription = "Sample Access DB connection";

                Console.WriteLine("External DB connection added:");
                Console.WriteLine($"  ConnectionString : {dbConn.ConnectionString}");
                Console.WriteLine($"  Command          : {dbConn.Command}");
                Console.WriteLine($"  CommandType      : {dbConn.CommandType}");
                Console.WriteLine($"  BackgroundRefresh: {dbConn.BackgroundRefresh}");

                // ------------------------------------------------------------
                // Modify the workbook (e.g., add a new sheet with a formula)
                // ------------------------------------------------------------
                Worksheet newSheet = workbook.Worksheets.Add("Summary");
                newSheet.Cells["A1"].PutValue("Total Customers");
                // Simple formula referencing the table data (adjust range as needed)
                newSheet.Cells["B1"].Formula = "=COUNTA(SampleData!B2:B100)";
                workbook.CalculateFormula();

                // ------------------------------------------------------------
                // Save the workbook as XLSB while preserving external connections
                // ------------------------------------------------------------
                XlsbSaveOptions saveOptions = new XlsbSaveOptions
                {
                    // Preserve external connection settings (default behavior)
                    // Additional options can be set here if required
                    ExportAllColumnIndexes = true,
                    ClearData = false,
                    CreateDirectory = true,
                    RefreshChartCache = true
                };

                Console.WriteLine($"Saving workbook as XLSB to \"{outputPath}\"...");
                workbook.Save(outputPath, saveOptions);
                Console.WriteLine("Save operation completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
