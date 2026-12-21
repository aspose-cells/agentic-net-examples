// Title: Set a custom values column header (DataFieldHeaderName) for an Excel PivotTable using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# rename values column header in PivotTable | set DataFieldHeaderName property for PivotTable with Aspose.Cells .NET | custom label for PivotTable data area using Aspose.Cells API | change PivotTable values field caption programmatically in C# | example to modify PivotTable data caption in an Excel workbook with Aspose.Cells
// Tags: Aspose.Cells PivotTable DataFieldHeaderName | C# set pivot table values header | Excel PivotTable custom data caption | Aspose.Cells .NET pivot table header customization | modify pivot table data field caption C#

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableDataCaptionDemo
{
    // This C# example creates a workbook, populates it with sample sales data, adds a PivotTable, and uses the DataFieldHeaderName property to set a custom label ("Total Sales") for the values column header. The pivot is refreshed, calculated, and saved as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // ------------------------------------------------------------
                // Populate sample data for the pivot table
                // ------------------------------------------------------------
                // Header row
                cells["A1"].Value = "Product";
                cells["B1"].Value = "Region";
                cells["C1"].Value = "Sales";

                // Data rows
                string[,] data = new string[,]
                {
                    { "Bike", "North", "1200" },
                    { "Bike", "South", "1500" },
                    { "Car",  "North", "2000" },
                    { "Car",  "South", "2500" },
                    { "Truck","North", "3000" },
                    { "Truck","South", "3500" }
                };

                for (int i = 0; i < data.GetLength(0); i++)
                {
                    cells[$"A{i + 2}"].Value = data[i, 0];
                    cells[$"B{i + 2}"].Value = data[i, 1];
                    cells[$"C{i + 2}"].Value = double.Parse(data[i, 2]);
                }

                // ------------------------------------------------------------
                // Create a pivot table
                // ------------------------------------------------------------
                // Define the source data range and the destination top‑left cell
                string sourceRange = "A1:C7";
                string destinationCell = "E3";

                PivotTableCollection pivotTables = sheet.PivotTables;
                int pivotIndex = pivotTables.Add(sourceRange, destinationCell, "SalesPivot");
                PivotTable pivot = pivotTables[pivotIndex];

                // Add fields to the pivot table areas
                // Row field: Product (column index 0)
                // Column field: Region (column index 1)
                // Data field: Sales (column index 2)
                pivot.AddFieldToArea(PivotFieldType.Row, 0);
                pivot.AddFieldToArea(PivotFieldType.Column, 1);
                pivot.AddFieldToArea(PivotFieldType.Data, 2);

                // ------------------------------------------------------------
                // Set the custom caption for the values column header
                // ------------------------------------------------------------
                // The property that controls the header of the data (values) area
                // is DataFieldHeaderName. Setting it changes the text shown in the
                // pivot table for the values column.
                pivot.DataFieldHeaderName = "Total Sales";

                // Refresh and calculate the pivot table so that the changes take effect
                pivot.RefreshData();
                pivot.CalculateData();

                // ------------------------------------------------------------
                // Save the workbook
                // ------------------------------------------------------------
                string outputPath = "PivotTable_DataCaption_Demo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Pivot table created successfully. File saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors – do not hide failures
                Console.WriteLine("An error occurred while creating the pivot table:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
