// Title: How to refresh an Aspose.Cells PivotTable in C# after updating its source data range
// Common Searches: Aspose.Cells C# refresh pivot table after modifying source cells | Update pivot cache programmatically with Aspose.Cells .NET | Use RefreshData and CalculateData to recalculate an Aspose.Cells pivot table | PivotTableCalculateOption RefreshData example in C# | Recalculate Aspose.Cells pivot table after changing data range | C# code to refresh pivot table cache in Excel workbook using Aspose
// Tags: Aspose.Cells pivot table refresh data | C# refresh pivot cache Aspose.Cells | PivotTableCalculateOption RefreshData C# | Aspose.Cells programmatic pivot recalculation | update pivot source range Aspose.Cells .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The example creates a workbook, fills it with sample data, adds a pivot table on range A1:C7, and calculates it. After changing source cells, it shows two ways to update the pivot: calling RefreshData followed by CalculateData, and using PivotTableCalculateOption with RefreshData set to true before CalculateData. Each step saves the workbook to demonstrate the refreshed results.
class Program
{
    static void Main()
    {
        try
        {
            // ------------------------------------------------------------
            // 1. Create a workbook and fill it with sample source data
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Header row
            cells["A1"].PutValue("Category");
            cells["B1"].PutValue("Year");
            cells["C1"].PutValue("Amount");

            // Sample rows
            string[] categories = { "Apple", "Banana", "Apple", "Banana", "Apple", "Banana" };
            int[] years = { 2020, 2020, 2021, 2021, 2022, 2022 };
            double[] amounts = { 100, 150, 200, 250, 300, 350 };

            for (int i = 0; i < categories.Length; i++)
            {
                cells[i + 1, 0].PutValue(categories[i]);   // Column A
                cells[i + 1, 1].PutValue(years[i]);       // Column B
                cells[i + 1, 2].PutValue(amounts[i]);     // Column C
            }

            // ------------------------------------------------------------
            // 2. Add a pivot table based on the source range A1:C7
            // ------------------------------------------------------------
            string sourceRange = "A1:C7";
            int pivotIndex = sheet.PivotTables.Add(sourceRange, "E3", "SalesPivot");
            PivotTable pivot = sheet.PivotTables[pivotIndex];

            // Configure pivot fields
            pivot.AddFieldToArea(PivotFieldType.Row, "Category");
            pivot.AddFieldToArea(PivotFieldType.Column, "Year");
            pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

            // Initial calculation
            pivot.RefreshData();
            pivot.CalculateData();

            // Save the workbook before any modifications
            workbook.Save("PivotBeforeRefresh.xlsx", SaveFormat.Xlsx);
            Console.WriteLine("Saved initial workbook as PivotBeforeRefresh.xlsx");

            // ------------------------------------------------------------
            // 3. Modify the source data (simulate recent changes)
            // ------------------------------------------------------------
            cells[2, 2].PutValue(500); // Change amount in row 3 (C3)
            cells[5, 2].PutValue(800); // Change amount in row 6 (C6)

            // ------------------------------------------------------------
            // 4. Refresh the pivot table to reflect the new source data
            // ------------------------------------------------------------
            // Method A: Explicit RefreshData + CalculateData
            pivot.RefreshData();
            pivot.CalculateData();

            workbook.Save("PivotAfterRefresh_Explicit.xlsx", SaveFormat.Xlsx);
            Console.WriteLine("Saved workbook after explicit RefreshData/CalculateData as PivotAfterRefresh_Explicit.xlsx");

            // ------------------------------------------------------------
            // 5. Demonstrate the alternative using PivotTableCalculateOption
            // ------------------------------------------------------------
            // Change another source cell
            cells[3, 2].PutValue(600); // Change amount in row 4 (C4)

            PivotTableCalculateOption calcOption = new PivotTableCalculateOption
            {
                RefreshData = true   // Instruct the calculation to refresh the cache first
            };
            pivot.CalculateData(calcOption);

            workbook.Save("PivotAfterRefresh_Option.xlsx", SaveFormat.Xlsx);
            Console.WriteLine("Saved workbook after CalculateData with RefreshData option as PivotAfterRefresh_Option.xlsx");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
