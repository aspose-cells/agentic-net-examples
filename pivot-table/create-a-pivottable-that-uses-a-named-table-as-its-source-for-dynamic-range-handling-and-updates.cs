// Title: Create a PivotTable from a named ListObject table and auto‑expand its range with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# create pivot table from ListObject named table | how to refresh pivot cache after adding rows to a ListObject in Aspose.Cells | dynamic pivot table range expansion using Aspose.Cells .NET | C# Aspose.Cells set page filter field in a pivot table | apply built‑in pivot style with Aspose.Cells C# | update Aspose.Cells pivot after appending rows to a table
// Tags: create pivot from ListObject Aspose.Cells | update pivot after table expansion Aspose.Cells | dynamic range handling for pivot tables Aspose.Cells | apply built‑in pivot style Aspose.Cells | add page filter field to pivot Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Tables;

namespace PivotFromNamedTableDemo
{
    // The example creates a workbook, defines a ListObject named "SalesData", adds a PivotTable based on that table, configures row, column, data, and page fields, applies a built‑in style, saves the file, then appends rows to the table, resizes it, refreshes the pivot cache, recalculates the data, and saves the updated workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Get the first worksheet and name it
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // Populate sample data (5 columns, 10 rows)
                Cells cells = sheet.Cells;
                string[] headers = { "Region", "Product", "Category", "Date", "Sales" };
                for (int c = 0; c < headers.Length; c++)
                {
                    cells[0, c].PutValue(headers[c]);
                }

                Random rnd = new Random();
                string[] regions = { "North", "South", "East", "West" };
                string[] products = { "Apple", "Banana", "Cherry", "Date" };
                string[] categories = { "Fruit", "Berry" };

                for (int r = 1; r <= 10; r++)
                {
                    cells[r, 0].PutValue(regions[rnd.Next(regions.Length)]);
                    cells[r, 1].PutValue(products[rnd.Next(products.Length)]);
                    cells[r, 2].PutValue(categories[rnd.Next(categories.Length)]);
                    cells[r, 3].PutValue(DateTime.Today.AddDays(-rnd.Next(30)));
                    cells[r, 4].PutValue(rnd.Next(100, 1000));
                }

                // Convert the range into a ListObject (named table)
                // Table will cover A1:E11 (header + 10 rows)
                ListObjectCollection tables = sheet.ListObjects;
                int tableIndex = tables.Add(0, 0, 10, 4, true);
                ListObject table = tables[tableIndex];
                table.DisplayName = "SalesData";          // Friendly name (used as table name in formulas)
                table.ShowTotals = true;
                table.ListColumns[4].TotalsCalculation = TotalsCalculation.Sum; // Sum of Sales

                // Destination cell for the pivot table
                const string pivotDestination = "G3";
                const string pivotName = "SalesPivot";

                // Add the pivot table using the overload that accepts address strings
                PivotTableCollection pivots = sheet.PivotTables;
                int pivotIndex = pivots.Add("=" + table.DisplayName, pivotDestination, pivotName);
                PivotTable pivot = pivots[pivotIndex];

                // Configure the pivot fields
                pivot.AddFieldToArea(PivotFieldType.Row, "Region");
                pivot.AddFieldToArea(PivotFieldType.Column, "Category");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");
                pivot.AddFieldToArea(PivotFieldType.Page, "Product"); // Page filter

                // Apply a built‑in style
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // Refresh and calculate the pivot data
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // Save the workbook after initial creation
                string outputPath = "PivotFromTable.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved: {outputPath}");

                // -----------------------------------------------------------------
                // Demonstrate dynamic range handling:
                // Add more rows to the table after the pivot has been created.
                // The pivot will need to be refreshed to include the new data.
                // -----------------------------------------------------------------
                Console.WriteLine("Adding new rows to the table...");

                // Append 5 new rows to the table (the table automatically expands)
                for (int i = 0; i < 5; i++)
                {
                    int newRow = table.EndRow + 1; // Row after the current table
                    cells[newRow, 0].PutValue(regions[rnd.Next(regions.Length)]);
                    cells[newRow, 1].PutValue(products[rnd.Next(products.Length)]);
                    cells[newRow, 2].PutValue(categories[rnd.Next(categories.Length)]);
                    cells[newRow, 3].PutValue(DateTime.Today.AddDays(-rnd.Next(30)));
                    cells[newRow, 4].PutValue(rnd.Next(100, 1000));

                    // Resize the table to include the new row
                    table.Resize(table.StartRow, table.StartColumn, newRow, table.EndColumn, true);
                }

                // Refresh the pivot to pick up the expanded table data
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // Save the updated workbook
                string updatedPath = "PivotFromTable_Updated.xlsx";
                workbook.Save(updatedPath, SaveFormat.Xlsx);
                Console.WriteLine($"Updated workbook saved (pivot refreshed): {updatedPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
