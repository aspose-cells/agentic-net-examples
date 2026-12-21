// Title: How to retrieve a pivot table’s external connection and display its connection string with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# get external connection of a pivot table | retrieve source data connection string from pivot table using Aspose.Cells | C# example for PivotTable.GetSourceDataConnections method | log external connection details of a pivot table in Aspose.Cells | fallback to ExternalConnectionDataSource property Aspose.Cells older version
// Tags: pivot table external connection Aspose.Cells | GetSourceDataConnections API C# | Aspose.Cells retrieve pivot source connection | log external connection string C# | fallback ExternalConnectionDataSource property

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.ExternalConnections;

namespace PivotExternalConnectionDemo
{
    // The sample loads or creates a workbook with a pivot table, accesses the first pivot table, obtains its external data source via the GetSourceDataConnections API (or the legacy ExternalConnectionDataSource property), and writes the connection name, ID, and connection string to the console.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the workbook. Adjust as needed.
            const string workbookPath = "PivotExternalConnection.xlsx";

            Workbook workbook;

            // Load an existing workbook if it exists; otherwise create a sample workbook.
            if (File.Exists(workbookPath))
            {
                try
                {
                    workbook = new Workbook(workbookPath);
                    Console.WriteLine($"Loaded workbook \"{workbookPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook: {ex.Message}");
                    return;
                }
            }
            else
            {
                // Create a new workbook with sample data and a pivot table (no external connection).
                workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Sample data
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Region");
                sheet.Cells["C1"].PutValue("Sales");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue("North");
                sheet.Cells["C2"].PutValue(1200);
                sheet.Cells["A3"].PutValue("Apple");
                sheet.Cells["B3"].PutValue("South");
                sheet.Cells["C3"].PutValue(850);
                sheet.Cells["A4"].PutValue("Orange");
                sheet.Cells["B4"].PutValue("North");
                sheet.Cells["C4"].PutValue(950);
                sheet.Cells["A5"].PutValue("Orange");
                sheet.Cells["B5"].PutValue("South");
                sheet.Cells["C5"].PutValue(1100);

                // Add a pivot table based on the internal range A1:C5
                int pivotIndex = sheet.PivotTables.Add("=Sheet1!A1:C5", "E3", "DemoPivot");
                PivotTable pivot = sheet.PivotTables[pivotIndex];

                // Configure the pivot fields (optional)
                pivot.AddFieldToArea(PivotFieldType.Row, "Product");
                pivot.AddFieldToArea(PivotFieldType.Column, "Region");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Save the workbook for later inspection
                workbook.Save(workbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Created sample workbook \"{workbookPath}\" with an internal pivot table.");
            }

            // ------------------------------------------------------------
            // Retrieve the external connection associated with the first pivot table
            // ------------------------------------------------------------
            try
            {
                Worksheet firstSheet = workbook.Worksheets[0];

                if (firstSheet.PivotTables.Count == 0)
                {
                    Console.WriteLine("No pivot tables found in the first worksheet.");
                    return;
                }

                PivotTable pivotTable = firstSheet.PivotTables[0];

                // Modern API (available from Aspose.Cells 23.9+)
                // Returns an array of ExternalConnection objects used as the source.
                ExternalConnection[] sourceConnections = pivotTable.GetSourceDataConnections();

                ExternalConnection externalConnection = null;

                if (sourceConnections != null && sourceConnections.Length > 0)
                {
                    // For this demo we take the first connection.
                    externalConnection = sourceConnections[0];
                }
                else
                {
                    // Fallback to the obsolete property for older versions.
#pragma warning disable CS0618 // Suppress obsolete warning
                    externalConnection = pivotTable.ExternalConnectionDataSource;
#pragma warning restore CS0618
                }

                if (externalConnection != null)
                {
                    Console.WriteLine("External connection found for the pivot table.");
                    Console.WriteLine($"Connection Name   : {externalConnection.Name}");
                    Console.WriteLine($"Connection Id     : {externalConnection.Id}");
                    Console.WriteLine($"Connection String : {externalConnection.ConnectionString}");
                }
                else
                {
                    Console.WriteLine("No external connection associated with the pivot table.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while retrieving the external connection: {ex.Message}");
            }
        }
    }
}
