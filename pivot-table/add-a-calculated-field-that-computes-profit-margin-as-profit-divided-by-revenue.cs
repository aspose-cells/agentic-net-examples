// Title: Create a profit‑margin calculated field in an Excel pivot table using Aspose.Cells for .NET (C#)
// Common Searches: how to add a profit margin calculated field to an Excel pivot table with Aspose.Cells C# | Aspose.Cells C# pivot table calculated field example for profit over revenue | formatting a calculated pivot field as percentage using Aspose.Cells .NET | refresh and calculate pivot data after adding a calculated field in Aspose.Cells | C# code to create a pivot table and add a custom calculated field with Aspose.Cells
// Tags: Aspose.Cells pivot calculated field C# | profit margin calculated field Excel pivot | format pivot data field as percentage Aspose.Cells | refresh calculate pivot table Aspose.Cells | add data field to pivot area C#

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The example creates a workbook, populates it with product, revenue, and profit data, builds a pivot table, adds a calculated field named ProfitMargin (Profit/Revenue), places it in the data area, formats it as a percentage, refreshes and calculates the pivot, and saves the file as an XLSX workbook.
class Program
{
    static void Main()
    {
        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet worksheet = workbook.Worksheets[0];
        Cells cells = worksheet.Cells;

        // Populate sample data: Product, Revenue, Profit
        cells["A1"].PutValue("Product");
        cells["B1"].PutValue("Revenue");
        cells["C1"].PutValue("Profit");

        string[] products = { "Apple", "Banana", "Cherry", "Date", "Elderberry" };
        double[] revenues = { 1000, 1500, 1200, 800, 950 };
        double[] profits = { 200, 300, 180, 120, 190 };

        for (int i = 0; i < products.Length; i++)
        {
            cells[i + 1, 0].PutValue(products[i]);   // Column A
            cells[i + 1, 1].PutValue(revenues[i]);  // Column B
            cells[i + 1, 2].PutValue(profits[i]);   // Column C
        }

        // Create a pivot table based on the data range A1:C6 and place it starting at A10
        PivotTableCollection pivotTables = worksheet.PivotTables;
        int pivotIndex = pivotTables.Add("=Sheet1!A1:C6", "A10", "ProfitPivot");
        PivotTable pivot = pivotTables[pivotIndex];

        // Add fields to the pivot table
        pivot.AddFieldToArea(PivotFieldType.Row, "Product");
        pivot.AddFieldToArea(PivotFieldType.Data, "Revenue");
        pivot.AddFieldToArea(PivotFieldType.Data, "Profit");

        // Add a calculated field: ProfitMargin = Profit / Revenue
        pivot.AddCalculatedField("ProfitMargin", "Profit/Revenue");

        // Include the calculated field in the data area of the pivot table
        pivot.AddFieldToArea(PivotFieldType.Data, "ProfitMargin");

        // Optional: format the calculated field as a percentage
        for (int i = 0; i < pivot.DataFields.Count; i++)
        {
            if (pivot.DataFields[i].Name.Equals("ProfitMargin", StringComparison.OrdinalIgnoreCase))
            {
                // Built‑in number format index 10 corresponds to Percentage (0.00%)
                pivot.DataFields[i].Number = 10;
                break;
            }
        }

        // Refresh and calculate the pivot table data
        pivot.RefreshData();
        pivot.CalculateData();

        // Save the workbook
        string outputPath = "PivotCalculatedField.xlsx";
        workbook.Save(outputPath, SaveFormat.Xlsx);
        Console.WriteLine($"Workbook saved to '{outputPath}'.");
    }
}
