// Title: C# example: display row grand totals while suppressing column grand totals in an Aspose.Cells pivot table
// Common Searches: Aspose.Cells C# pivot table show row grand total hide column total | set RowGrand true and ColumnGrand false in Aspose.Cells pivot | C# code to hide column grand totals in Excel pivot using Aspose.Cells | how to configure grand total visibility for a pivot table with Aspose.Cells for .NET | Aspose.Cells pivot table grand total settings example in C#
// Tags: Aspose.Cells pivot row grand total | Aspose.Cells hide column grand total | C# Aspose.Cells pivot table configuration | Excel pivot grand total visibility Aspose.Cells | Aspose.Cells pivot refresh calculate

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotGrandTotalsDemo
{
    // The sample creates a workbook, populates it with fruit, year, and amount data, adds a pivot table on the range A1:C7, assigns Fruit to rows, Year to columns, and Amount as the summed data field. It then enables row grand totals (RowGrand = true) and disables column grand totals (ColumnGrand = false), refreshes and calculates the pivot, and saves the file as PivotGrandTotalsDemo.xlsx.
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
                cells["A1"].PutValue("Fruit");
                cells["B1"].PutValue("Year");
                cells["C1"].PutValue("Amount");

                // Data rows
                string[] fruits = { "Apple", "Banana", "Apple", "Banana", "Apple", "Banana" };
                int[] years   = { 2020, 2020, 2021, 2021, 2022, 2022 };
                int[] amounts = { 50, 60, 70, 80, 90, 100 };

                for (int i = 0; i < fruits.Length; i++)
                {
                    cells[i + 2, 0].PutValue(fruits[i]);   // Column A
                    cells[i + 2, 1].PutValue(years[i]);    // Column B
                    cells[i + 2, 2].PutValue(amounts[i]);  // Column C
                }

                // -------------------------------------------------
                // Add a pivot table based on the data range
                // -------------------------------------------------
                // Data source range: A1:C7 (including header)
                // Destination top‑left cell for the pivot table: E3
                // Pivot table name: "FruitPivot"
                PivotTableCollection pivots = sheet.PivotTables;
                int pivotIndex = pivots.Add("=Sheet1!A1:C7", "E3", "FruitPivot");
                PivotTable pivot = pivots[pivotIndex];

                // -------------------------------------------------
                // Configure the pivot fields
                // -------------------------------------------------
                // Row field: Fruit
                // Column field: Year
                // Data field: Amount (summed)
                pivot.AddFieldToArea(PivotFieldType.Row, "Fruit");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

                // -------------------------------------------------
                // Set grand total visibility
                // -------------------------------------------------
                // Show row grand totals
                pivot.RowGrand = true;          // Show row grand totals

                // Hide column grand totals
                // The ColumnGrand property is marked as obsolete but still functional.
                pivot.ColumnGrand = false;      // Hide column grand totals

                // -------------------------------------------------
                // Refresh and calculate the pivot table
                // -------------------------------------------------
                pivot.RefreshData();
                pivot.CalculateData();

                // -------------------------------------------------
                // Save the workbook
                // -------------------------------------------------
                string outputPath = "PivotGrandTotalsDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the pivot table:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
