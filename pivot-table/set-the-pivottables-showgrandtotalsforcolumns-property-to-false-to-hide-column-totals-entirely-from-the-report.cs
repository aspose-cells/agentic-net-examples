// Title: Hide column grand totals in an Aspose.Cells PivotTable using C# by setting ShowColumnGrandTotals to false
// Common Searches: Aspose.Cells C# hide column grand totals in pivot table | set ShowColumnGrandTotals false in Aspose.Cells PivotTable | remove column totals from Excel pivot using Aspose.Cells .NET | how to disable column grand totals in an Aspose.Cells generated report | C# code to hide column grand totals in Excel pivot with Aspose | Aspose.Cells pivot table hide column grand totals example
// Tags: Aspose.Cells PivotTable hide column grand totals | C# ShowColumnGrandTotals property usage | Excel pivot column totals suppression with Aspose.Cells | Aspose.Cells .NET pivot table customization | disable column grand totals in Excel report

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotGrandTotalsDemo
{
    // The example creates a workbook, fills it with product, region, and sales data, adds a PivotTable, assigns Product to rows, Region to columns, and Sales as the data field, then hides column grand totals by setting ShowColumnGrandTotals to false, refreshes and calculates the pivot, and saves the file as PivotHideColumnGrandTotals.xlsx.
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

                // Populate sample data with headers
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Region");
                cells["C1"].PutValue("Sales");

                // Sample data rows
                string[] products = { "A", "B", "A", "B", "C", "C" };
                string[] regions  = { "North", "North", "South", "South", "North", "South" };
                double[] sales    = { 1000, 1500, 1200, 1300, 800, 900 };

                for (int i = 0; i < products.Length; i++)
                {
                    cells[i + 2, 0].PutValue(products[i]);   // Column A
                    cells[i + 2, 1].PutValue(regions[i]);    // Column B
                    cells[i + 2, 2].PutValue(sales[i]);      // Column C
                }

                // Add a pivot table based on the data range A1:C7
                // Destination top‑left cell is E3 and the pivot table name is "SalesPivot"
                int pivotIndex = sheet.PivotTables.Add("=Sheet1!A1:C7", "E3", "SalesPivot");
                PivotTable pivot = sheet.PivotTables[pivotIndex];

                // Configure the pivot fields
                pivot.AddFieldToArea(PivotFieldType.Row, "Product");   // Row field
                pivot.AddFieldToArea(PivotFieldType.Column, "Region"); // Column field
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");    // Data field (sum)

                // Hide column grand totals completely
                pivot.ShowColumnGrandTotals = false;

                // (Optional) hide row grand totals as well
                // pivot.ShowRowGrandTotals = false;

                // Refresh the pivot cache and calculate the data
                pivot.RefreshData();
                pivot.CalculateData();

                // Save the workbook
                string outputPath = "PivotHideColumnGrandTotals.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\". Column grand totals are hidden.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
