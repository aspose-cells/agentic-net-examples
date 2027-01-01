// Title: How to create a pivot table in a worksheet with a defined source range and destination cell using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create pivot table from range A1:D9 and place it at cell F3 | Add a pivot table with rows Category and Product, column Region, data Sales using Aspose.Cells | Set a built‑in style for a pivot table and refresh data in an Aspose.Cells workbook | Specify source data range for a pivot table programmatically with Aspose.Cells .NET | Programmatically add a pivot table to an existing worksheet using Aspose.Cells C#
// Tags: source range pivot table Aspose.Cells | destination cell placement Aspose.Cells | configure pivot fields rows columns data C# | apply built‑in pivot style Aspose.Cells | refresh calculate pivot cache Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The example creates a new Workbook, populates it with sample data, defines the source range A1:D9 and the destination cell F3, adds a pivot table named "SalesPivot", assigns Category and Product to rows, Region to columns, and Sales to data, applies a built‑in style, refreshes and calculates the pivot cache, and saves the workbook as PivotTableCreated.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // ------------------------------------------------------------
            // 1. Create a new workbook and get the first worksheet.
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // ------------------------------------------------------------
            // 2. Populate sample data (including a header row).
            // ------------------------------------------------------------
            string[] headers = { "Category", "Product", "Region", "Sales" };
            for (int c = 0; c < headers.Length; c++)
                cells[0, c].Value = headers[c];

            object[,] data = {
                { "Fruit",     "Apple",    "North", 120 },
                { "Fruit",     "Apple",    "South",  80 },
                { "Fruit",     "Banana",   "North", 150 },
                { "Fruit",     "Banana",   "South", 130 },
                { "Vegetable", "Carrot",   "North",  90 },
                { "Vegetable", "Carrot",   "South",  70 },
                { "Vegetable", "Broccoli", "North", 110 },
                { "Vegetable", "Broccoli", "South",  95 }
            };

            for (int i = 0; i < data.GetLength(0); i++)
                for (int j = 0; j < data.GetLength(1); j++)
                    cells[i + 1, j].Value = data[i, j];

            // ------------------------------------------------------------
            // 3. Define the source data range (including headers) and the
            //    destination cell where the pivot table will be placed.
            // ------------------------------------------------------------
            string sourceRange = "=Sheet1!A1:D9";   // A1:D9 covers headers + data
            string destinationCell = "F3";          // Top‑left cell of the pivot table

            // ------------------------------------------------------------
            // 4. Add a new pivot table to the worksheet.
            // ------------------------------------------------------------
            PivotTableCollection pivotTables = worksheet.PivotTables;
            int pivotIndex = pivotTables.Add(sourceRange, destinationCell, "SalesPivot");
            PivotTable pivotTable = pivotTables[pivotIndex];

            // ------------------------------------------------------------
            // 5. Configure the pivot table fields.
            // ------------------------------------------------------------
            // Rows: Category → Product
            pivotTable.AddFieldToArea(PivotFieldType.Row, "Category");
            pivotTable.AddFieldToArea(PivotFieldType.Row, "Product");

            // Columns: Region
            pivotTable.AddFieldToArea(PivotFieldType.Column, "Region");

            // Data: Sales (default aggregation is Sum)
            pivotTable.AddFieldToArea(PivotFieldType.Data, "Sales");

            // Optional: Apply a built‑in style.
            pivotTable.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

            // Refresh the pivot cache and calculate the results.
            pivotTable.RefreshData();
            pivotTable.CalculateData();

            // ------------------------------------------------------------
            // 6. Save the workbook.
            // ------------------------------------------------------------
            string outputPath = "PivotTableCreated.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Pivot table successfully created. Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            // Any unexpected error will be reported here.
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
