// Title: Refresh and calculate a PivotTable after adding a calculated field with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# refresh pivot cache and calculate data for a new calculated field | How to recalculate Aspose.Cells pivot table after adding tax calculation field | C# programmatically update calculated field values in an Aspose.Cells pivot table | PivotTable.CalculateData usage example in Aspose.Cells after schema change | Why calculated field shows no values in Aspose.Cells pivot table and how to fix
// Tags: PivotTable.CalculateData Aspose.Cells C# | add calculated field to Aspose.Cells pivot table | refresh pivot cache programmatically Aspose.Cells | tax calculation field in Aspose.Cells pivot table | populate pivot data after schema modification Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The example creates a workbook, fills sample sales data, builds a pivot table on range A1:C7, adds a calculated field 'SalesWithTax' defined as [Sales] * 1.1, refreshes the pivot cache, calls CalculateData to compute the new values, and saves the workbook as PivotWithCalculatedField.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and get the first worksheet.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // -----------------------------------------------------------------
            // 2. Populate sample data for the pivot table.
            // -----------------------------------------------------------------
            // Headers
            cells["A1"].PutValue("Category");
            cells["B1"].PutValue("Region");
            cells["C1"].PutValue("Sales");

            // Data rows
            string[] categories = { "Fruit", "Fruit", "Vegetable", "Vegetable", "Fruit", "Vegetable" };
            string[] regions    = { "North", "South", "North", "South", "East",  "West" };
            double[] sales      = { 120, 150, 80, 90, 200, 70 };

            for (int i = 0; i < categories.Length; i++)
            {
                cells[i + 2, 0].PutValue(categories[i]); // Column A
                cells[i + 2, 1].PutValue(regions[i]);   // Column B
                cells[i + 2, 2].PutValue(sales[i]);     // Column C
            }

            // -----------------------------------------------------------------
            // 3. Add a PivotTable based on the data range.
            // -----------------------------------------------------------------
            PivotTableCollection pivots = sheet.PivotTables;
            // Data range = A1:C7 (including header row)
            int pivotIndex = pivots.Add("=Sheet1!A1:C7", "E3", "SalesPivot");
            PivotTable pivot = pivots[pivotIndex];

            // -----------------------------------------------------------------
            // 4. Configure the PivotTable fields.
            // -----------------------------------------------------------------
            pivot.AddFieldToArea(PivotFieldType.Row, "Category");   // Row field
            pivot.AddFieldToArea(PivotFieldType.Column, "Region");  // Column field
            pivot.AddFieldToArea(PivotFieldType.Data, "Sales");     // Data field

            // -----------------------------------------------------------------
            // 5. Add a calculated field.
            //    Example: Sales with a 10% tax = [Sales] * 1.1
            // -----------------------------------------------------------------
            // The formula must reference the source field name inside brackets.
            pivot.AddCalculatedField("SalesWithTax", "[Sales] * 1.1");

            // -----------------------------------------------------------------
            // 6. Refresh the pivot cache and calculate the pivot data.
            //    This step is required for the calculated field to appear
            //    with correct values.
            // -----------------------------------------------------------------
            pivot.RefreshData();   // Pull latest source data into the cache
            pivot.CalculateData(); // Populate the pivot range with calculated results

            // -----------------------------------------------------------------
            // 7. Save the workbook.
            // -----------------------------------------------------------------
            string outputPath = "PivotWithCalculatedField.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            // -----------------------------------------------------------------
            // 8. Demonstrate that the pivot data is accessible.
            // -----------------------------------------------------------------
            Console.WriteLine("Pivot table with calculated field created successfully.");
            Console.WriteLine($"Saved workbook to: {outputPath}");
            // Example: read a cell inside the pivot range (E5 is the first data cell)
            Console.WriteLine($"Value at E5 (first data cell): {cells["E5"].StringValue}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
