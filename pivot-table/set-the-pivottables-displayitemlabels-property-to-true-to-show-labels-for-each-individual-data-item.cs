// Title: How to display item labels for each data point in an Aspose.Cells PivotTable using C#
// Common Searches: Aspose.Cells C# show item labels in pivot table | Enable data item labels in Excel pivot table with Aspose.Cells | C# example for displaying item labels in Aspose.Cells pivot tables | Set DisplayItemLabels true in Aspose.Cells pivot table C# code | Aspose.Cells pivot table default item label behavior
// Tags: Aspose.Cells pivot table item labels | C# create pivot table with Aspose.Cells | Aspose.Cells refresh calculate pivot data | Excel pivot table styling Aspose.Cells | Aspose.Cells pivot table label visibility

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableDisplayItemLabelsDemo
{
    // The example creates a new Workbook, fills it with sample product, region, and sales data, adds a PivotTable covering A1:C7 at cell A10, assigns row, column, and data fields, applies a medium style, refreshes and calculates the pivot data, and saves the file as PivotTable_DisplayItemLabels.xlsx. Aspose.Cells does not expose a DisplayItemLabels property; item labels for data fields are shown by default.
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
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Region");
                cells["C1"].PutValue("Sales");

                string[] products = { "Apple", "Banana", "Apple", "Banana", "Apple", "Banana" };
                string[] regions = { "North", "North", "South", "South", "East", "East" };
                double[] sales = { 1200, 850, 950, 1100, 1300, 900 };

                for (int i = 0; i < products.Length; i++)
                {
                    int row = i + 2; // start from row 2 (A2)
                    cells[$"A{row}"].PutValue(products[i]);
                    cells[$"B{row}"].PutValue(regions[i]);
                    cells[$"C{row}"].PutValue(sales[i]);
                }

                // Add a pivot table that covers the data range A1:C7 and place it at A10
                PivotTableCollection pivots = sheet.PivotTables;
                // Use the overload that specifies source range, destination cell and a name
                int pivotIndex = pivots.Add("=Sheet1!A1:C7", "A10", "PivotTable1");
                PivotTable pivot = pivots[pivotIndex];

                // Add fields to the pivot table
                pivot.AddFieldToArea(PivotFieldType.Row, "Product");
                pivot.AddFieldToArea(PivotFieldType.Column, "Region");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Aspose.Cells does not expose a direct DisplayItemLabels property.
                // The default behavior already shows item labels for data fields.

                // Optional: set a style for better visual appearance
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // Refresh and calculate the pivot table data
                pivot.RefreshData();
                pivot.CalculateData();

                // Save the workbook to a file
                string outputPath = "PivotTable_DisplayItemLabels.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the pivot table:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
