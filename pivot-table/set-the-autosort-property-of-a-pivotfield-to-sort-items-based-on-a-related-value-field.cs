// Title: Set PivotField.IsAutoSort to sort pivot table rows by a data field using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# enable auto sort for pivot row field based on sales column | C# code to automatically sort pivot table rows by a value field in Aspose.Cells | How to configure PivotField.AutoSortField property in Aspose.Cells .NET | Sorting pivot rows ascending by the first data field with Aspose.Cells C# example | Refresh pivot cache after enabling auto‑sort on a PivotField in Aspose.Cells
// Tags: Aspose.Cells pivot auto sort rows | C# PivotField IsAutoSort usage | Aspose.Cells AutoSortField configuration | pivot table row sorting by data field C# | refresh pivot cache Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The example creates a workbook, fills columns with region and sales data, adds a pivot table, places the Region field in the row area and Sales in the data area, then enables auto‑sorting on the Region row field to sort ascending based on the first data field (Sales). After refreshing the pivot cache and calculating data, the workbook is saved.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Populate sample data for the pivot table
            // Header row
            cells["A1"].Value = "Region";
            cells["B1"].Value = "Sales";

            // Data rows
            string[] regions = { "North", "South", "East", "West", "North", "South", "East", "West" };
            double[] sales =   { 1000,   1500,   800,   1200,   1100,   1300,   900,   1150 };

            for (int i = 0; i < regions.Length; i++)
            {
                cells[i + 2, 0].Value = regions[i];   // Column A (Region)
                cells[i + 2, 1].Value = sales[i];     // Column B (Sales)
            }

            // Add a pivot table based on the data range A1:B9
            // Destination top‑left cell is D3, and the pivot table name is "SalesPivot"
            int pivotIndex = sheet.PivotTables.Add("A1:B9", "D3", "SalesPivot");
            PivotTable pivotTable = sheet.PivotTables[pivotIndex];

            // Add fields to the pivot table:
            //   - Region as a row field
            //   - Sales as a data (value) field
            pivotTable.AddFieldToArea(PivotFieldType.Row, "Region");
            pivotTable.AddFieldToArea(PivotFieldType.Data, "Sales");

            // Retrieve the row field (Region) to configure auto‑sorting
            PivotField regionField = pivotTable.RowFields["Region"]; // or pivotTable.RowFields[0]

            // Enable auto‑sort, set ascending order, and sort by the first data field (Sales)
            regionField.IsAutoSort = true;
            regionField.IsAscendSort = true;
            regionField.AutoSortField = 0; // 0 = first data field (Sales)

            // Refresh the pivot cache and calculate the data
            pivotTable.RefreshData();
            pivotTable.CalculateData();

            // Save the workbook
            string outputPath = "PivotAutoSortDemo.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook successfully saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
