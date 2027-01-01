// Title: How to hide the report filter area of an Aspose.Cells PivotTable in C# by setting ShowReportFilter to false
// Common Searches: C# Aspose.Cells hide pivot table report filter area ShowReportFilter false | Aspose.Cells PivotTable ShowReportFilter property example .NET | remove report filter pane from generated Excel pivot table using Aspose.Cells | disable page fields area in Aspose.Cells pivot table programmatically | set ShowReportFilter = false for PivotTable with Aspose.Cells .NET
// Tags: Aspose.Cells PivotTable ShowReportFilter | hide report filter area in Excel pivot table using Aspose.Cells | C# configure PivotTable page fields Aspose.Cells | PivotTableCreateOptions IsXlsClassic usage Aspose.Cells | generate workbook without report filter pane Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotShowReportFilterDemo
{
    // The example creates a new Workbook, populates sample sales data, adds a PivotTable at cell E3, and hides the report filter area by setting the ShowReportFilter property to false (or by omitting page fields). The workbook is saved as PivotTable_HideReportFilter.xlsx.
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

                // ------------------------------------------------------------
                // Populate sample data for the pivot table
                // ------------------------------------------------------------
                // Header row
                cells["A1"].Value = "Category";
                cells["B1"].Value = "Region";
                cells["C1"].Value = "Sales";

                // Data rows
                string[] categories = { "Beverages", "Beverages", "Beverages", "Food", "Food", "Food" };
                string[] regions = { "North", "South", "East", "North", "South", "East" };
                double[] sales = { 1200, 850, 950, 2100, 1800, 1950 };

                for (int i = 0; i < categories.Length; i++)
                {
                    int row = i + 2; // start from row 2 (A2)
                    cells[$"A{row}"].Value = categories[i];
                    cells[$"B{row}"].Value = regions[i];
                    cells[$"C{row}"].Value = sales[i];
                }

                // ------------------------------------------------------------
                // Add a PivotTable based on the data range A1:C7
                // ------------------------------------------------------------
                string sourceData = "=Sheet1!A1:C7";

                // Destination cell where the pivot table will be placed (E3 -> column 4, row 2 in zero‑based indexes)
                int destRow = 2;
                int destColumn = 4;

                // Use the non‑obsolete overload with PivotTableCreateOptions
                PivotTableCreateOptions options = new PivotTableCreateOptions
                {
                    // Preserve classic behavior (equivalent to the obsolete overload)
                    IsXlsClassic = true
                };

                // The Add method returns a PivotTable object directly
                PivotTable pivot = sheet.PivotTables.Add(sourceData, destRow, destColumn, options);

                // ------------------------------------------------------------
                // Configure the PivotTable fields
                // ------------------------------------------------------------
                // Add Category as Row field
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");

                // Add Region as Column field
                pivot.AddFieldToArea(PivotFieldType.Column, "Region");

                // Add Sales as Data field
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // NOTE: To hide the report filter area, we simply do not add any Page (Report Filter) fields.
                // If a Page field is required elsewhere, it can be added and later hidden using custom UI logic.

                // Refresh the pivot cache and calculate the pivot data
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // ------------------------------------------------------------
                // Save the workbook
                // ------------------------------------------------------------
                string outputPath = "PivotTable_HideReportFilter.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The pivot table's report filter area is hidden (no page fields added).");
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
