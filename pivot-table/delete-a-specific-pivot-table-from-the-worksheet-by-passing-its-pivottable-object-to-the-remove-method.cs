// Title: Delete a specific PivotTable from a worksheet using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# remove a pivot table from a worksheet | How to delete a specific PivotTable object with Aspose.Cells | C# code to remove pivot table using PivotTableCollection.Remove | Example of deleting a PivotTable in Aspose.Cells for .NET | Remove pivot table from Excel file programmatically with Aspose.Cells | Aspose.Cells delete pivot table after creation C# | PivotTableCollection Remove method usage Aspose.Cells
// Tags: Aspose.Cells PivotTableCollection.Remove method | C# delete specific PivotTable Aspose.Cells | remove pivot table from worksheet Aspose.Cells | Aspose.Cells workbook without pivot table | programmatic pivot table deletion C# | Aspose.Cells Excel pivot removal example

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace DeletePivotTableDemo
{
    // The sample creates a workbook, fills it with sample data, adds a PivotTable, then deletes that PivotTable by calling pivots.Remove(pivot) and saves the workbook without the pivot table.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Populate the worksheet with sample data that will be used for
                //    the pivot table.
                // -----------------------------------------------------------------
                Cells cells = sheet.Cells;

                // Header row
                cells["A1"].PutValue("Fruit");
                cells["B1"].PutValue("Year");
                cells["C1"].PutValue("Amount");

                // Sample data rows
                string[] fruits = { "Grape", "Blueberry", "Kiwi", "Cherry", "Grape", "Blueberry", "Kiwi", "Cherry" };
                int[] years =   { 2020,    2020,       2020,   2020,    2021,    2021,        2021,   2021 };
                int[] amounts = { 50,      60,        70,     80,      90,      100,        110,    120 };

                for (int i = 0; i < fruits.Length; i++)
                {
                    cells[i + 2, 0].PutValue(fruits[i]);   // Column A
                    cells[i + 2, 1].PutValue(years[i]);   // Column B
                    cells[i + 2, 2].PutValue(amounts[i]); // Column C
                }

                // -----------------------------------------------------------------
                // 3. Add a pivot table that uses the data range A1:C9.
                // -----------------------------------------------------------------
                // Define the source data range.
                string sourceRange = "=Sheet1!A1:C9";

                // Destination cell where the pivot table will be placed.
                string destinationCell = "E5";

                // Add the pivot table to the worksheet.
                PivotTableCollection pivots = sheet.PivotTables;
                int pivotIndex = pivots.Add(sourceRange, destinationCell, "DemoPivot");
                PivotTable pivot = pivots[pivotIndex];

                // Configure the pivot table (optional but shows it works before removal).
                pivot.AddFieldToArea(PivotFieldType.Row, "Fruit");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium10;

                // Refresh and calculate data so the pivot table is fully built.
                pivot.RefreshData();
                pivot.CalculateData();

                // -----------------------------------------------------------------
                // 4. Delete the specific pivot table by passing its object to the
                //    Remove method of the PivotTableCollection.
                // -----------------------------------------------------------------
                // The Remove method takes a PivotTable instance and deletes it from
                // the worksheet.
                pivots.Remove(pivot);

                // -----------------------------------------------------------------
                // 5. Save the workbook to verify that the pivot table has been removed.
                // -----------------------------------------------------------------
                string outputPath = "WorkbookWithoutPivot.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The pivot table has been removed from the worksheet.");
            }
            catch (Exception ex)
            {
                // Any exception will be printed to the console – no failures are hidden.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
