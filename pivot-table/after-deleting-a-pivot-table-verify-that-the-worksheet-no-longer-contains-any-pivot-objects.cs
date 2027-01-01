// Title: Remove a pivot table from a worksheet and verify its absence using Aspose.Cells for .NET (C#)
// Common Searches: how to programmatically delete a pivot table in Aspose.Cells C# | check if worksheet contains any pivot tables after removal with Aspose.Cells | Aspose.Cells PivotTableCollection.RemoveAt example for deleting pivot tables | C# code to confirm zero pivot tables in a worksheet using Aspose.Cells | validate pivot table deletion in an Excel file with Aspose.Cells .NET
// Tags: Aspose.Cells remove pivot table programmatically | PivotTableCollection.RemoveAt usage Aspose.Cells | validate no pivot tables in worksheet Aspose.Cells | C# Aspose.Cells workbook after pivot deletion | Aspose.Cells save workbook without pivot tables

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableDeletionVerification
{
    // The example creates a workbook, adds sample data, inserts a pivot table, removes it with PivotTableCollection.RemoveAt, checks that PivotTables.Count is zero to confirm removal, and saves the file as PivotTableDeletionResult.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "DataSheet";

                // Populate sample data for the pivot table
                Cells cells = worksheet.Cells;
                cells["A1"].PutValue("Fruit");
                cells["B1"].PutValue("Year");
                cells["C1"].PutValue("Amount");

                string[] fruits = { "Apple", "Banana", "Cherry", "Apple", "Banana", "Cherry" };
                int[] years = { 2020, 2020, 2020, 2021, 2021, 2021 };
                int[] amounts = { 50, 60, 70, 80, 90, 100 };

                for (int i = 0; i < fruits.Length; i++)
                {
                    cells[i + 1, 0].PutValue(fruits[i]);   // Column A
                    cells[i + 1, 1].PutValue(years[i]);   // Column B
                    cells[i + 1, 2].PutValue(amounts[i]); // Column C
                }

                // Define the source range for the pivot table
                string sourceRange = "=DataSheet!A1:C7";

                // Add a pivot table to the worksheet
                PivotTableCollection pivotTables = worksheet.PivotTables;
                int pivotIndex = pivotTables.Add(sourceRange, "E5", "SamplePivot");
                PivotTable pivot = pivotTables[pivotIndex];

                // Configure the pivot table (optional, just to ensure it is fully created)
                pivot.AddFieldToArea(PivotFieldType.Row, "Fruit");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // Refresh and calculate data to finalize the pivot table
                pivot.RefreshData();
                pivot.CalculateData();

                Console.WriteLine($"Pivot tables before deletion: {pivotTables.Count}");
                if (pivotTables.Count == 0)
                {
                    Console.WriteLine("Unexpected: No pivot tables were created.");
                    return;
                }

                // Delete the pivot table
                // Since we only added one pivot table, its index is 0 (or pivotIndex)
                // Use RemoveAt to delete it
                pivotTables.RemoveAt(pivotIndex);

                // Verify that the worksheet no longer contains any pivot tables
                int remainingPivots = pivotTables.Count;
                if (remainingPivots == 0)
                {
                    Console.WriteLine("Success: All pivot tables have been removed from the worksheet.");
                }
                else
                {
                    Console.WriteLine($"Failure: {remainingPivots} pivot table(s) still remain after deletion.");
                }

                // Optionally, save the workbook to inspect the result manually
                workbook.Save("PivotTableDeletionResult.xlsx", SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
