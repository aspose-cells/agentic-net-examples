// Title: How to assign a custom display name to a PivotTable report filter using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set custom caption for pivot table page field | Change pivot table report filter label programmatically with Aspose.Cells | Set display name of pivot table filter field in a .NET workbook | Customize pivot table page field caption using Aspose.Cells API | Update pivot table filter caption before refreshing data in C#
// Tags: Aspose.Cells pivot table page field caption | C# set pivot report filter display name | Aspose.Cells modify pivot filter label | pivot table filter caption Aspose.Cells | Aspose.Cells refresh pivot after label update

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableReportFilterCaptionDemo
{
    // The example creates a workbook, fills it with sample data, adds a PivotTable with row, column, data, and page (report filter) fields, then changes the DisplayName of the first page field to "Select Region:" before refreshing and calculating the pivot and saving the file as an XLSX workbook.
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

                // -------------------------------------------------
                // Populate sample data for the pivot table
                // -------------------------------------------------
                // Header row
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Region");
                cells["C1"].PutValue("Year");
                cells["D1"].PutValue("Sales");

                // Sample data rows
                string[] categories = { "Fruit", "Fruit", "Vegetable", "Vegetable", "Beverage", "Beverage" };
                string[] regions = { "North", "South", "North", "South", "North", "South" };
                int[] years = { 2020, 2020, 2021, 2021, 2020, 2021 };
                double[] sales = { 1200, 1500, 800, 950, 2000, 2100 };

                for (int i = 0; i < categories.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2
                    cells[$"A{row}"].PutValue(categories[i]);
                    cells[$"B{row}"].PutValue(regions[i]);
                    cells[$"C{row}"].PutValue(years[i]);
                    cells[$"D{row}"].PutValue(sales[i]);
                }

                // -------------------------------------------------
                // Create the pivot table
                // -------------------------------------------------
                // Define the source data range
                string sourceData = "=Sheet1!A1:D7";

                // Destination top‑left cell for the pivot table (F3)
                // Row index and column index are zero‑based
                int destRow = 2;    // Row 3 (zero‑based)
                int destCol = 5;    // Column F (zero‑based)

                // Add the pivot table (using the overload that accepts name)
                PivotTableCollection pivots = sheet.PivotTables;
                int pivotIndex = pivots.Add(sourceData, destRow, destCol, "SalesPivot");
                PivotTable pivot = pivots[pivotIndex];

                // -------------------------------------------------
                // Add fields to the pivot table
                // -------------------------------------------------
                // Row field
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");

                // Column field
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");

                // Data field (aggregated sum)
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Report filter field
                pivot.AddFieldToArea(PivotFieldType.Page, "Region");

                // -------------------------------------------------
                // Customize the report filter caption
                // -------------------------------------------------
                if (pivot.PageFields.Count > 0)
                {
                    // Get the first (and only) report filter field we added
                    PivotField filterField = pivot.PageFields[0];

                    // Assign a new descriptive caption
                    filterField.DisplayName = "Select Region:";
                }
                else
                {
                    Console.WriteLine("No report filter fields were added to the pivot table.");
                }

                // -------------------------------------------------
                // Refresh and calculate the pivot table
                // -------------------------------------------------
                // Refresh data (re‑read source range) and calculate aggregates
                pivot.RefreshData();
                pivot.CalculateData();

                // -------------------------------------------------
                // Save the workbook
                // -------------------------------------------------
                string outputPath = "PivotReportFilterCaptionDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
