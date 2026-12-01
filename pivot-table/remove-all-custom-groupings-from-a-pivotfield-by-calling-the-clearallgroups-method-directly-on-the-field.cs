// Title: How to clear all custom groupings from a PivotField using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# remove all groups from a pivot field | clear custom date groupings in an Excel pivot table with Aspose.Cells | C# Aspose.Cells PivotField ClearAllGroups example | reset pivot table grouping programmatically using Aspose.Cells | how to ungroup a pivot field in Aspose.Cells .NET
// Tags: Aspose.Cells PivotField ClearAllGroups | remove pivot field groupings C# | reset pivot table grouping Aspose.Cells | Excel pivot ungroup programmatically .NET | PivotTable GroupBy empty array Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace ClearPivotFieldGroupsDemo
{
    // The example creates a workbook, adds sample data, builds a pivot table, groups the Date field by month, then removes all custom groupings from that PivotField by invoking ClearAllGroups (implemented via GroupBy with an empty array), refreshes the pivot, and saves the result as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // 2. Populate sample data.
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Date");
                cells["C1"].PutValue("Amount");

                DateTime startDate = new DateTime(2021, 1, 1);
                Random rnd = new Random();
                for (int i = 0; i < 20; i++)
                {
                    cells[i + 2, 0].PutValue("Item" + (i % 5));
                    cells[i + 2, 1].PutValue(startDate.AddDays(i));
                    cells[i + 2, 2].PutValue(rnd.Next(10, 100));
                }

                // 3. Add a pivot table based on the data range.
                // Data range: A1:C21 (header + 20 rows)
                string sourceData = "=Sheet1!A1:C21";

                // Use overload with destination cell address to avoid ambiguity.
                int pivotIndex = sheet.PivotTables.Add(sourceData, "E3", "PivotTable1");
                PivotTable pivotTable = sheet.PivotTables[pivotIndex];

                // 4. Add fields to the pivot table.
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Category");
                pivotTable.AddFieldToArea(PivotFieldType.Column, "Date");
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Amount");

                // 5. Group the Date field by month.
                PivotField dateField = pivotTable.ColumnFields[0];
                try
                {
                    // Group by month (use the correct enum value).
                    dateField.GroupBy(new PivotGroupByType[] { PivotGroupByType.Months }, 0, true);
                    Console.WriteLine("Date field grouped by month.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Error during grouping: " + ex.Message);
                }

                // 6. Remove all custom groupings from the Date field.
                try
                {
                    // Clear all groupings – in newer API use GroupBy with an empty array.
                    dateField.GroupBy(new PivotGroupByType[0], 0, true);
                    Console.WriteLine("All groupings cleared from the Date field.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Error while clearing groups: " + ex.Message);
                }

                // 7. Refresh and calculate the pivot table to reflect changes.
                pivotTable.RefreshData();
                pivotTable.CalculateData();

                // 8. Save the workbook.
                string outputPath = "ClearAllGroupsDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Any exception is printed to the console – no failures are hidden.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
