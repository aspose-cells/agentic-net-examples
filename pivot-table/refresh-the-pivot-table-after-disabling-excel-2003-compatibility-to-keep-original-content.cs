// Title: Refresh an Aspose.Cells PivotTable after turning off Excel 2003 compatibility to keep long text values in C#
// Common Searches: how to keep long text in an Aspose.Cells pivot table after disabling Excel 2003 compatibility | C# refresh pivot cache after setting IsExcel2003Compatible to false with Aspose.Cells | Aspose.Cells pivot table truncates strings over 255 characters how to prevent | example code to refresh pivot table and calculate data in Aspose.Cells .NET | disable Excel 2003 compatibility for pivot tables using Aspose.Cells C#
// Tags: pivot table cache refresh Aspose.Cells | long text preservation in Aspose.Cells pivot | IsExcel2003Compatible false usage Aspose.Cells | calculate pivot data Aspose.Cells C# | pivot table compatibility mode Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotRefreshDemo
{
    // The example creates a workbook with a 300‑character description, builds a pivot table on a separate sheet, disables Excel 2003 compatibility to avoid truncation, calls RefreshData and CalculateData to update the cache, and saves the result as an .xlsx file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // ------------------------------------------------------------
                // 1. Populate source data with a long text ( > 255 characters )
                // ------------------------------------------------------------
                Worksheet dataSheet = workbook.Worksheets[0];
                dataSheet.Name = "Data";

                // Header row
                dataSheet.Cells["A1"].PutValue("Product");
                dataSheet.Cells["B1"].PutValue("Description");
                dataSheet.Cells["C1"].PutValue("Quantity");
                dataSheet.Cells["D1"].PutValue("Date");

                // Sample rows
                dataSheet.Cells["A2"].PutValue("Widget");
                dataSheet.Cells["B2"].PutValue("Short description");
                dataSheet.Cells["C2"].PutValue(10);
                dataSheet.Cells["D2"].PutValue(DateTime.Now);

                // Long description exceeding 255 characters
                string longDesc = new string('X', 300);
                dataSheet.Cells["A3"].PutValue("Gadget");
                dataSheet.Cells["B3"].PutValue(longDesc);
                dataSheet.Cells["C3"].PutValue(5);
                dataSheet.Cells["D3"].PutValue(DateTime.Now.AddDays(-1));

                // ------------------------------------------------------------
                // 2. Add a worksheet that will contain the pivot table
                // ------------------------------------------------------------
                Worksheet pivotSheet = workbook.Worksheets.Add("PivotTable");

                // ------------------------------------------------------------
                // 3. Create the pivot table
                //    Using the overload: Add(string name, string sourceDataRange, string destinationCell, bool useSameSource)
                // ------------------------------------------------------------
                int pivotIndex = pivotSheet.PivotTables.Add(
                    "MyPivot",          // Pivot table name
                    "A1:D3",            // Source data range (including header)
                    "A5",               // Destination cell (top‑left corner of the pivot table)
                    false);             // Do not use the same source (standard behavior)

                PivotTable pivotTable = pivotSheet.PivotTables[pivotIndex];

                // ------------------------------------------------------------
                // 4. Configure fields (Product as row, Description as data to show text)
                // ------------------------------------------------------------
                pivotTable.AddFieldToArea(PivotFieldType.Row, 0);      // Column A – Product
                pivotTable.AddFieldToArea(PivotFieldType.Data, 1);     // Column B – Description

                // ------------------------------------------------------------
                // 5. Disable Excel 2003 compatibility so long strings are not truncated
                // ------------------------------------------------------------
                pivotTable.IsExcel2003Compatible = false;

                // ------------------------------------------------------------
                // 6. Refresh and calculate the pivot table
                // ------------------------------------------------------------
                // RefreshData gathers data from the source range into the pivot cache.
                // CalculateData writes the cached data into the worksheet cells.
                pivotTable.RefreshData();
                pivotTable.CalculateData();

                // ------------------------------------------------------------
                // 7. Save the workbook
                // ------------------------------------------------------------
                string outputPath = "PivotTable_Refresh_No2003Compatibility.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Pivot table refreshed with IsExcel2003Compatible = false.");
                Console.WriteLine("Long description (300 characters) should be fully retained in the pivot table.");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors – do not hide failures
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
