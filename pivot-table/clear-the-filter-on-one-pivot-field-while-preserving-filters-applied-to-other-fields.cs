// Title: How to clear a page filter on a single PivotTable field while keeping other filters using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# remove page filter from a pivot field without resetting other filters | clear specific pivot table filter programmatically with Aspose.Cells .NET | set ShowAllItems true to unfilter a pivot page field in C# Aspose.Cells | preserve column filters while resetting row filter in Aspose.Cells PivotTable | example code to clear pivot page filter in Aspose.Cells for .NET
// Tags: Aspose.Cells pivot table clear page filter | C# ShowAllItems property pivot | programmatic pivot field filter reset Aspose.Cells | preserve other pivot filters .NET | Excel pivot table filter manipulation Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace ClearSpecificPivotFieldFilter
{
    // The example creates a workbook with sample data, builds a PivotTable, applies a page filter to show only one item, then clears that specific filter by setting ShowAllItems to true while leaving any other filters intact, recalculates the PivotTable, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the output workbook
                string outputPath = "ClearSpecificPivotFieldFilter.xlsx";

                // ------------------------------------------------------------
                // 1. Create a workbook and fill it with sample data
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header row
                cells["A1"].PutValue("Fruit");
                cells["B1"].PutValue("Year");
                cells["C1"].PutValue("Amount");

                // Sample data (9 rows)
                string[] fruits = { "Apple", "Banana", "Cherry", "Apple", "Banana", "Cherry", "Apple", "Banana", "Cherry" };
                int[] years =   { 2020,   2020,   2020,   2021,   2021,   2021,   2022,   2022,   2022 };
                int[] amounts = { 120,   150,   200,   130,   160,   210,   140,   170,   220 };

                for (int i = 0; i < fruits.Length; i++)
                {
                    cells[i + 1, 0].PutValue(fruits[i]);   // Fruit column
                    cells[i + 1, 1].PutValue(years[i]);   // Year column
                    cells[i + 1, 2].PutValue(amounts[i]); // Amount column
                }

                // ------------------------------------------------------------
                // 2. Add a PivotTable to the worksheet
                // ------------------------------------------------------------
                PivotTableCollection pivotTables = sheet.PivotTables;
                // Data range A1:C9, place pivot starting at E2, name it "SalesPivot"
                int pivotIndex = pivotTables.Add("=Sheet1!A1:C9", "E2", "SalesPivot");
                PivotTable pivot = pivotTables[pivotIndex];

                // Add fields to the pivot table
                pivot.AddFieldToArea(PivotFieldType.Row, "Fruit");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");
                pivot.AddFieldToArea(PivotFieldType.Page, "Fruit"); // adds a page filter

                // The default aggregation for numeric fields is Sum, so explicit setting is unnecessary.

                // Refresh the pivot cache and calculate the pivot data
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // ------------------------------------------------------------
                // 3. Apply filters to demonstrate the scenario
                // ------------------------------------------------------------
                // a) Apply a filter on the Page field (Fruit) – show only the first item (Apple)
                PivotField pageFruitField = pivot.PageFields[0];
                pageFruitField.CurrentPageItem = 0; // filter to "Apple" only

                // b) (Optional) Apply a filter on the Column field (Year) – hide the year 2022
                // For brevity, this example leaves the column filter untouched.

                // Re‑calculate after applying the page filter
                pivot.CalculateData();

                // ------------------------------------------------------------
                // 4. Clear the filter on the Page field while preserving other filters
                // ------------------------------------------------------------
                // Setting ShowAllItems = true removes any page filter on this field.
                pageFruitField.ShowAllItems = true;

                // Re‑calculate after clearing the specific filter
                pivot.CalculateData();

                // ------------------------------------------------------------
                // 5. Save the workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
