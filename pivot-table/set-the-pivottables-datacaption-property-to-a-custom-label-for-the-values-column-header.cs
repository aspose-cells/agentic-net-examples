// Title: How to set a custom values column caption for an Excel PivotTable using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set custom caption for pivot table values column | Change pivot table data field header name with Aspose.Cells .NET | Set DataCaption property on PivotTable in Aspose.Cells example | Rename the Values column header in an Excel pivot using Aspose.Cells | Aspose.Cells PivotTable DataFieldHeaderName usage in C# code | Fallback to DataCaption property for older Aspose.Cells versions
// Tags: custom data caption for PivotTable Aspose.Cells | set values column header using DataFieldHeaderName | pivot table header rename .NET Excel | fallback to DataCaption reflection Aspose.Cells | Excel pivot table customization C# SDK

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotDataCaptionDemo
{
    // The sample creates a workbook, fills it with product, region, and sales data, adds a PivotTable over the range A1:C7, assigns Product, Region, and Sales to row, column, and data areas, then sets a custom caption for the values column using the DataFieldHeaderName property (with a reflection fallback to the older DataCaption property), refreshes and calculates the pivot, and saves the result as an XLSX file.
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

                // Populate sample data for the pivot table
                // Header row
                cells["A1"].Value = "Product";
                cells["B1"].Value = "Region";
                cells["C1"].Value = "Sales";

                // Data rows
                string[] products = { "Bike", "Bike", "Car", "Car", "Bike", "Car" };
                string[] regions  = { "North", "South", "North", "South", "East", "West" };
                double[] sales    = { 1200, 1500, 2000, 2500, 1800, 2200 };

                for (int i = 0; i < products.Length; i++)
                {
                    int row = i + 2; // start from row 2 (A2)
                    cells[$"A{row}"].Value = products[i];
                    cells[$"B{row}"].Value = regions[i];
                    cells[$"C{row}"].Value = sales[i];
                }

                // Add a pivot table that covers the data range A1:C7 and place it at E3
                PivotTableCollection pivotTables = sheet.PivotTables;
                int pivotIndex = pivotTables.Add("=Sheet1!A1:C7", "E3", "SalesPivot");
                PivotTable pivot = pivotTables[pivotIndex];

                // Add fields to the pivot table
                // Row field: Product (column index 0)
                // Column field: Region (column index 1)
                // Data field: Sales (column index 2)
                pivot.AddFieldToArea(PivotFieldType.Row, 0);
                pivot.AddFieldToArea(PivotFieldType.Column, 1);
                pivot.AddFieldToArea(PivotFieldType.Data, 2);

                // Set a custom caption for the values column header (Data Caption)
                // The property is called DataCaption in older versions; in newer versions it is DataFieldHeaderName.
                // We'll try both to be safe.
                try
                {
                    // Preferred property (newer SDK)
                    pivot.DataFieldHeaderName = "Custom Sales Values";
                }
                catch (Exception)
                {
                    // Fallback for older SDKs
                    var dataCaptionProp = typeof(PivotTable).GetProperty("DataCaption");
                    if (dataCaptionProp != null && dataCaptionProp.CanWrite)
                    {
                        dataCaptionProp.SetValue(pivot, "Custom Sales Values");
                    }
                    else
                    {
                        Console.WriteLine("Unable to set Data Caption – property not found.");
                    }
                }

                // Refresh and calculate the pivot table data
                pivot.RefreshData();
                pivot.CalculateData();

                // Save the workbook to a file
                string outputPath = "PivotTable_DataCaption_Demo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Pivot table created and saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
