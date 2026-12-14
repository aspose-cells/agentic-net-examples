// Title: Set a custom data caption for a PivotTable with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set pivot table data field header name | Change data caption of a PivotTable programmatically using Aspose.Cells | Rename pivot table data column to "Sales Amount" in .NET | How to use DataFieldHeaderName property for PivotTable in C# | Apply custom data field header in an Aspose.Cells PivotTable example | Create a PivotTable with a custom data caption using Aspose.Cells
// Tags: Aspose.Cells PivotTable DataFieldHeaderName | C# set pivot table data caption | custom data field header Aspose.Cells | pivot table style PivotTableStyleMedium9 | Aspose.Cells create pivot table from range | refresh and calculate pivot table Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableDataCaptionDemo
{
    // The example creates a new workbook, populates it with product, region, and amount data, adds a PivotTable named "SalesPivot", assigns row, column, and data fields, sets the DataFieldHeaderName to "Sales Amount" to customize the data caption, applies the built‑in PivotTableStyleMedium9 style, refreshes and calculates the PivotTable, and saves the file as PivotTable_With_DataCaption.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Populate sample data
            // Header row
            cells["A1"].Value = "Product";
            cells["B1"].Value = "Region";
            cells["C1"].Value = "Amount";

            // Data rows
            string[] products = { "Apple", "Apple", "Banana", "Banana", "Cherry", "Cherry" };
            string[] regions  = { "North", "South", "North", "South", "North", "South" };
            double[] amounts  = { 1200, 1500, 800, 950, 400, 600 };

            for (int i = 0; i < products.Length; i++)
            {
                int row = i + 2; // data starts at row 2 (A2)
                cells[$"A{row}"].Value = products[i];
                cells[$"B{row}"].Value = regions[i];
                cells[$"C{row}"].Value = amounts[i];
            }

            // Add a PivotTable to the worksheet
            // Source range: A1:C7 (including header)
            // Destination top‑left cell: E3
            // PivotTable name: SalesPivot
            PivotTableCollection pivots = sheet.PivotTables;
            int pivotIndex = pivots.Add("=Sheet1!A1:C7", "E3", "SalesPivot");
            PivotTable pivot = pivots[pivotIndex];

            // Add fields to the PivotTable
            pivot.AddFieldToArea(PivotFieldType.Row, "Product");   // Row field
            pivot.AddFieldToArea(PivotFieldType.Column, "Region"); // Column field
            pivot.AddFieldToArea(PivotFieldType.Data, "Amount");   // Data field

            // Set the DataCaption (header of the data area) to "Sales Amount"
            // In Aspose.Cells the property is DataFieldHeaderName
            pivot.DataFieldHeaderName = "Sales Amount";

            // Optional: apply a built‑in style for better visual appearance
            pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

            // Refresh and calculate the PivotTable data
            pivot.RefreshData();
            pivot.CalculateData();

            // Save the workbook
            string outputPath = "PivotTable_With_DataCaption.xlsx";
            workbook.Save(outputPath);

            Console.WriteLine($"PivotTable created and saved to '{outputPath}'.");
        }
    }
}
