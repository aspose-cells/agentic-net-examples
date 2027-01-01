// Title: Disable automatic PivotTable refresh on workbook open and trigger manual refresh after data edits using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# disable PivotTable auto refresh on workbook open | How to manually refresh a PivotTable cache after editing source data with Aspose.Cells | Set ManualUpdate = true for PivotTable in Aspose.Cells .NET | Programmatic pivot refresh after changing cell values using Aspose.Cells | Control PivotTable refresh timing in a .NET workbook with Aspose.Cells
// Tags: Aspose.Cells PivotTable manual update mode | disable automatic pivot refresh Aspose.Cells | manual pivot cache refresh C# | PivotTable RefreshData method Aspose.Cells | Aspose.Cells workbook save after pivot refresh

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// Creates a workbook with sample data, adds a PivotTable, disables automatic refresh by setting ManualUpdate = true, saves the initial file, modifies a source cell, manually refreshes the pivot cache and recalculates the PivotTable, then saves the updated workbook.
class Program
{
    static void Main()
    {
        try
        {
            // ------------------------------------------------------------
            // 1. Create a new workbook and add sample source data
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet dataSheet = workbook.Worksheets[0];
            dataSheet.Name = "Data";

            Cells cells = dataSheet.Cells;

            // Header row
            cells["A1"].PutValue("Category");
            cells["B1"].PutValue("Year");
            cells["C1"].PutValue("Amount");

            // Sample rows
            string[] categories = { "Apple", "Banana", "Cherry", "Apple", "Banana", "Cherry" };
            int[] years = { 2020, 2020, 2020, 2021, 2021, 2021 };
            int[] amounts = { 50, 70, 90, 60, 80, 100 };

            for (int i = 0; i < categories.Length; i++)
            {
                cells[i + 2, 0].PutValue(categories[i]);   // Column A
                cells[i + 2, 1].PutValue(years[i]);       // Column B
                cells[i + 2, 2].PutValue(amounts[i]);     // Column C
            }

            // ------------------------------------------------------------
            // 2. Add a worksheet that will host the PivotTable
            // ------------------------------------------------------------
            Worksheet pivotSheet = workbook.Worksheets.Add("Pivot");

            // Create the PivotTable (source range = Data!A1:C7, destination = E3)
            int pivotIndex = pivotSheet.PivotTables.Add("=Data!A1:C7", "E3", "SalesPivot");
            PivotTable pivot = pivotSheet.PivotTables[pivotIndex];

            // ------------------------------------------------------------
            // 3. Configure the PivotTable fields
            // ------------------------------------------------------------
            pivot.AddFieldToArea(PivotFieldType.Row, "Category");
            pivot.AddFieldToArea(PivotFieldType.Column, "Year");
            pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

            // ------------------------------------------------------------
            // 4. Disable automatic refresh on workbook open
            //    and enable manual update mode for controlled refreshes
            // ------------------------------------------------------------
            // The EnableRefreshOnOpen property is not available in older versions.
            // Setting ManualUpdate = true ensures the pivot does not refresh automatically.
            pivot.ManualUpdate = true;

            // Initial calculation so the PivotTable shows data immediately
            pivot.PivotCache.Refresh();   // Pull latest source data into the pivot cache
            pivot.CalculateData();        // Re‑calculate the pivot results

            // ------------------------------------------------------------
            // 5. Save the initial workbook
            // ------------------------------------------------------------
            const string initialFile = "PivotManualRefresh.xlsx";
            workbook.Save(initialFile, SaveFormat.Xlsx);
            Console.WriteLine($"Initial workbook saved to '{initialFile}'.");
            Console.WriteLine("You may open the file, edit the source data manually, then re‑run this program to see the controlled refresh.");

            // ------------------------------------------------------------
            // 6. Simulate a user edit to the source data (programmatically)
            // ------------------------------------------------------------
            // Change the first amount from 50 to 200
            cells["C2"].PutValue(200);
            Console.WriteLine("Simulated user edit: cell C2 value changed to 200.");

            // ------------------------------------------------------------
            // 7. Manually refresh the PivotTable after the edit
            // ------------------------------------------------------------
            // Because ManualUpdate = true, the PivotTable will not refresh automatically.
            pivot.PivotCache.Refresh();   // Pull latest source data into the pivot cache
            pivot.CalculateData();        // Re‑calculate the pivot results

            // ------------------------------------------------------------
            // 8. Save the workbook after manual refresh
            // ------------------------------------------------------------
            const string refreshedFile = "PivotManualRefresh_Updated.xlsx";
            workbook.Save(refreshedFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook after manual refresh saved to '{refreshedFile}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
