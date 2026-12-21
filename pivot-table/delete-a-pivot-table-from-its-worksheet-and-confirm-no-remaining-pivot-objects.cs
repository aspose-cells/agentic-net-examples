// Title: Delete a worksheet pivot table and confirm its removal using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# remove pivot table from a worksheet | C# code to delete a pivot table and verify PivotTables count with Aspose.Cells | How to use PivotTables.RemoveAt to delete a pivot table in Aspose.Cells | Check that no pivot tables remain after deletion in Aspose.Cells .NET | Example of removing a pivot table and confirming removal in C# Aspose.Cells
// Tags: Aspose.Cells PivotTables.RemoveAt method | C# delete worksheet pivot table Aspose.Cells | verify zero PivotTables count Aspose.Cells | Aspose.Cells workbook pivot table deletion | C# Aspose.Cells pivot table removal verification

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The example creates a workbook, populates it with sample data, adds a pivot table, removes the pivot table using the PivotTables collection's RemoveAt method, checks that the worksheet's PivotTables count is zero, and saves the file as PivotTableDeleted.xlsx.
class Program
{
    static void Main()
    {
        // Path to the output workbook (optional, just for visual verification)
        const string outputPath = "PivotTableDeleted.xlsx";

        try
        {
            // ------------------------------------------------------------
            // 1. Create a new workbook and populate it with sample data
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
            int[] years   = { 2020, 2020, 2020, 2021, 2021, 2021, 2022, 2022, 2022 };
            int[] amounts = { 50, 60, 70, 55, 65, 75, 60, 70, 80 };

            for (int i = 0; i < fruits.Length; i++)
            {
                cells[i + 1, 0].PutValue(fruits[i]);   // Column A
                cells[i + 1, 1].PutValue(years[i]);   // Column B
                cells[i + 1, 2].PutValue(amounts[i]); // Column C
            }

            // ------------------------------------------------------------
            // 2. Add a pivot table based on the data range A1:C9
            // ------------------------------------------------------------
            // The data range string must include the sheet name.
            string dataRange = "=Sheet1!$A$1:$C$9";
            // Destination cell for the pivot table (top‑left corner)
            string pivotDestination = "E5";

            // Add the pivot table; the method returns the index of the new pivot table.
            int pivotIndex = sheet.PivotTables.Add(dataRange, pivotDestination, "SalesPivot");
            PivotTable pivot = sheet.PivotTables[pivotIndex];

            // Configure the pivot table: rows = Fruit, columns = Year, data = Sum of Amount
            pivot.AddFieldToArea(PivotFieldType.Row, 0);    // Fruit (field index 0)
            pivot.AddFieldToArea(PivotFieldType.Column, 1); // Year (field index 1)
            pivot.AddFieldToArea(PivotFieldType.Data, 2);   // Amount (field index 2)

            // Refresh and calculate the pivot data
            pivot.RefreshData();
            pivot.CalculateData();

            Console.WriteLine($"Pivot table '{pivot.Name}' added. Total pivot tables on sheet: {sheet.PivotTables.Count}");

            // ------------------------------------------------------------
            // 3. Delete the pivot table from the worksheet
            // ------------------------------------------------------------
            // PivotTableCollection implements IList, so RemoveAt can be used.
            sheet.PivotTables.RemoveAt(pivotIndex);
            Console.WriteLine("Pivot table removed.");

            // ------------------------------------------------------------
            // 4. Verify that no pivot tables remain on the worksheet
            // ------------------------------------------------------------
            int remaining = sheet.PivotTables.Count;
            if (remaining == 0)
            {
                Console.WriteLine("Verification succeeded: No pivot tables remain on the worksheet.");
            }
            else
            {
                Console.WriteLine($"Verification failed: {remaining} pivot table(s) still exist.");
            }

            // ------------------------------------------------------------
            // 5. Save the workbook (optional, shows the sheet without pivot)
            // ------------------------------------------------------------
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            // Any unexpected error will be reported here – do not hide failures.
            Console.WriteLine("An error occurred: " + ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
