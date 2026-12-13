// Title: Clear all row fields from an Aspose.Cells PivotTable in C# to reset its layout
// Common Searches: Aspose.Cells C# how to remove row fields from a pivot table | reset pivot table layout by clearing row fields using Aspose.Cells | PivotTable.RowFields.Clear example in .NET | C# code to clear row fields in an Aspose.Cells pivot table | programmatically delete all row fields from a pivot table with Aspose.Cells
// Tags: Aspose.Cells clear pivot rows C# | PivotTable.RowFields.Clear method Aspose.Cells | Aspose.Cells pivot layout reset | remove row fields from pivot table .NET | Aspose.Cells pivot table row field manipulation

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The example creates a workbook, adds sample product, region, and sales data, builds a pivot table, assigns 'Product' and 'Region' as row fields and 'Sales' as a data field, refreshes and calculates the pivot, then clears all row fields using PivotTable.RowFields.Clear, refreshes again, and saves the result as PivotTableRowFieldsCleared.xlsx.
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
            cells["A1"].PutValue("Product");
            cells["B1"].PutValue("Region");
            cells["C1"].PutValue("Sales");

            // Sample rows
            string[,] data = new string[,]
            {
                { "Bike", "North", "1000" },
                { "Bike", "South", "800" },
                { "Car",  "North", "1500" },
                { "Car",  "South", "1200" }
            };

            for (int i = 0; i < data.GetLength(0); i++)
            {
                cells[i + 2, 0].PutValue(data[i, 0]);
                cells[i + 2, 1].PutValue(data[i, 1]);
                cells[i + 2, 2].PutValue(Convert.ToDouble(data[i, 2]));
            }

            // Add a pivot table covering the data range
            int pivotIndex = sheet.PivotTables.Add("A1:C5", "E3", "DemoPivot");
            PivotTable pivot = sheet.PivotTables[pivotIndex];

            // Add row fields and a data field
            pivot.AddFieldToArea(PivotFieldType.Row, "Product");
            pivot.AddFieldToArea(PivotFieldType.Row, "Region");
            pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

            // Refresh and calculate before clearing row fields
            pivot.RefreshData();
            pivot.CalculateData();

            Console.WriteLine("Row fields before clear: " + pivot.RowFields.Count);
            foreach (PivotField rf in pivot.RowFields)
            {
                Console.WriteLine("- " + rf.Name);
            }

            // Clear all row fields to reset the layout
            pivot.RowFields.Clear();

            // Refresh and calculate after clearing
            pivot.RefreshData();
            pivot.CalculateData();

            Console.WriteLine("Row fields after clear: " + pivot.RowFields.Count);

            // Save the workbook to verify the result
            string outputPath = "PivotTableRowFieldsCleared.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine("Workbook saved to: " + outputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
