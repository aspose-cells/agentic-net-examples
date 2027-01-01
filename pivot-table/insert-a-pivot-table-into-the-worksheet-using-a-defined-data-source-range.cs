// Title: Insert a pivot table with a defined source range into an Excel worksheet using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# add pivot table from range A1:C7 | how to place a pivot table at cell E3 with Aspose.Cells .NET | set number format #,##0 for pivot data field using Aspose.Cells C# | apply PivotTableStyleMedium9 to a pivot table in Aspose.Cells | refresh and calculate pivot table after configuring fields in Aspose.Cells
// Tags: add pivot table with source range Aspose.Cells | set pivot table location Aspose.Cells | define pivot row and column fields Aspose.Cells | apply built‑in pivot style Aspose.Cells | format pivot data field number Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The example creates a new workbook, populates it with product, region, and sales data, defines the source range A1:C7, adds a pivot table named "SalesPivot" at cell E3, assigns Product to rows, Region to columns, and Sales to data, formats the data field with "#,##0", applies the built‑in style PivotTableStyleMedium9, refreshes and calculates the pivot, and saves the file as PivotTableDemo.xlsx.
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

            // Populate sample data (including headers)
            cells["A1"].PutValue("Product");
            cells["B1"].PutValue("Region");
            cells["C1"].PutValue("Sales");

            string[] products = { "Apple", "Apple", "Banana", "Banana", "Cherry", "Cherry" };
            string[] regions  = { "North", "South", "North", "South", "North", "South" };
            double[] sales    = { 1200, 1500, 800, 950, 400, 600 };

            for (int i = 0; i < products.Length; i++)
            {
                cells[i + 2, 0].PutValue(products[i]); // Column A
                cells[i + 2, 1].PutValue(regions[i]); // Column B
                cells[i + 2, 2].PutValue(sales[i]);   // Column C
            }

            // Define the source data range (including headers)
            string sourceData = "=Sheet1!$A$1:$C$7";

            // Destination cell where the pivot table will be placed
            string destinationCell = "E3";

            // Add a pivot table to the worksheet
            PivotTableCollection pivotTables = sheet.PivotTables;
            int pivotIndex = pivotTables.Add(sourceData, destinationCell, "SalesPivot");
            PivotTable pivot = pivotTables[pivotIndex];

            // Configure the pivot table fields
            pivot.AddFieldToArea(PivotFieldType.Row, "Product");
            pivot.AddFieldToArea(PivotFieldType.Column, "Region");
            pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

            // Set number format for the data field
            pivot.DataFields[0].NumberFormat = "#,##0";

            // Apply a built‑in style to the pivot table
            pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

            // Refresh and calculate the pivot table data
            pivot.RefreshData();
            pivot.CalculateData();

            // Save the workbook
            string outputPath = "PivotTableDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Pivot table successfully created and saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
