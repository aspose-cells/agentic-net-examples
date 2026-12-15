// Title: Add a profit‑margin calculated field to an Aspose.Cells PivotTable and format it as a percentage in C#
// Common Searches: Aspose.Cells C# add calculated field profit margin to pivot table | format calculated pivot field as percentage using Aspose.Cells .NET | how to compute profit divided by revenue in an Aspose.Cells pivot table | refresh pivot cache after inserting a custom calculation with Aspose.Cells | C# example creating a pivot table from a range and adding a custom field Aspose.Cells
// Tags: custom calculation field Aspose.Cells | pivot table data field percentage format Aspose.Cells | refresh pivot cache Aspose.Cells .NET | create pivot table from data range Aspose.Cells | ratio calculation field Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The sample creates a workbook, fills it with product, revenue, and profit data, and builds a PivotTable on that range. It adds a calculated field named ProfitMargin defined as Profit/Revenue, places the field in the data area, formats it as a percentage with two decimal places, refreshes the pivot cache, recalculates the data, and saves the result as ProfitMarginPivot.xlsx.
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

            // Populate sample data: Product, Revenue, Profit
            cells["A1"].PutValue("Product");
            cells["B1"].PutValue("Revenue");
            cells["C1"].PutValue("Profit");

            string[] products = { "Apple", "Banana", "Cherry", "Date", "Elderberry" };
            double[] revenues = { 1200.0, 850.0, 430.0, 670.0, 290.0 };
            double[] profits = { 300.0, 200.0, 90.0, 150.0, 70.0 };

            for (int i = 0; i < products.Length; i++)
            {
                int row = i + 2; // data starts at row 2 (A2, B2, C2)
                cells[$"A{row}"].PutValue(products[i]);
                cells[$"B{row}"].PutValue(revenues[i]);
                cells[$"C{row}"].PutValue(profits[i]);
            }

            // Create a pivot table based on the data range A1:C6
            PivotTableCollection pivots = sheet.PivotTables;

            // Use the non‑classic overload (new API) – place pivot at cell E2 (row index 1, column index 4)
            PivotTableCreateOptions options = new PivotTableCreateOptions
            {
                IsXlsClassic = true // preserve classic behavior
            };
            // The Add method with options returns a PivotTable directly
            PivotTable pivot = pivots.Add("=Sheet1!A1:C6", 1, 4, options);

            // Add Product as a row field
            pivot.AddFieldToArea(PivotFieldType.Row, "Product");

            // Add Profit as a data field (base value)
            pivot.AddFieldToArea(PivotFieldType.Data, "Profit");

            // Add a calculated field: ProfitMargin = Profit / Revenue
            pivot.AddCalculatedField("ProfitMargin", "Profit/Revenue");

            // Place the calculated field in the data area
            pivot.AddFieldToArea(PivotFieldType.Data, "ProfitMargin");

            // Format the calculated field as a percentage with two decimal places
            PivotField marginField = pivot.DataFields[pivot.DataFields.Count - 1];
            marginField.NumberFormat = "0.00%";

            // Refresh the pivot cache and calculate data
            pivot.PivotCache.Refresh();
            pivot.CalculateData();

            // Save the workbook
            string outputPath = "ProfitMarginPivot.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
