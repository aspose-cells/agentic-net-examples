// Title: Set PivotItem.Position to reorder a row field after RefreshData and CalculateData using Aspose.Cells for .NET
// Common Searches: how to change pivot row item order with Aspose.Cells C# after refreshing data | set PivotItem.Position programmatically in Aspose.Cells .NET | move a specific pivot item to the first position using Aspose.Cells API | reorder pivot table rows by index after CalculateData in C# | example of adjusting pivot item index after RefreshData in Aspose.Cells
// Tags: C# pivot table row item reordering | Aspose.Cells RefreshData CalculateData sequence | modify pivot item ordering with Aspose.Cells | save reordered pivot table to XLSX using .NET | Aspose.Cells .NET pivot table manipulation

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotItemPositionDemo
{
    // The example creates a workbook, adds sample data, builds a pivot table, refreshes and calculates the pivot cache, then changes the Position of the "Vegetable" row item to zero to move it to the top, recalculates the pivot table to apply the new ordering, and saves the result as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sample data for the pivot table
                // Header row
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Amount");

                // Data rows
                sheet.Cells["A2"].PutValue("Fruit");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["A3"].PutValue("Vegetable");
                sheet.Cells["B3"].PutValue(80);
                sheet.Cells["A4"].PutValue("Fruit");
                sheet.Cells["B4"].PutValue(150);
                sheet.Cells["A5"].PutValue("Grain");
                sheet.Cells["B5"].PutValue(200);
                sheet.Cells["A6"].PutValue("Vegetable");
                sheet.Cells["B6"].PutValue(70);

                // 3. Add a pivot table based on the data range
                // The pivot table will be placed starting at cell E3
                int pivotIndex = sheet.PivotTables.Add("=Sheet1!A1:B6", "E3", "SalesPivot");
                PivotTable pivotTable = sheet.PivotTables[pivotIndex];

                // 4. Configure the pivot table fields
                // Add "Category" as a row field
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Category");
                // Add "Amount" as a data field (sum)
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Amount");

                // 5. Refresh the pivot cache from the source data and calculate the pivot results
                pivotTable.RefreshData();      // Gathers data into the pivot cache
                pivotTable.CalculateData();   // Calculates the pivot table based on the cache

                // 6. Access the row field's pivot items
                PivotField rowField = pivotTable.RowFields[0]; // "Category" field
                PivotItemCollection items = rowField.PivotItems;

                Console.WriteLine("Pivot items before reordering:");
                foreach (PivotItem item in items)
                {
                    Console.WriteLine($"  Name = {item.Name}, Position = {item.Position}");
                }

                // 7. Set a specific position for a pivot item
                // Example: Move the item "Vegetable" to the first position (index 0)
                // Note: Position is zero‑based. Setting it to 0 makes it the first item.
                PivotItem vegetableItem = items["Vegetable"];
                if (vegetableItem != null)
                {
                    vegetableItem.Position = 0; // Move to the top
                    Console.WriteLine($"\nSet Position of \"Vegetable\" to {vegetableItem.Position}");
                }
                else
                {
                    Console.WriteLine("\nPivot item \"Vegetable\" not found.");
                }

                // 8. Re‑calculate the pivot table to apply the new ordering
                pivotTable.CalculateData();

                // 9. Verify the new ordering
                Console.WriteLine("\nPivot items after reordering:");
                foreach (PivotItem item in items)
                {
                    Console.WriteLine($"  Name = {item.Name}, Position = {item.Position}");
                }

                // 10. Save the workbook to a file
                string outputPath = "PivotItemPositionDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to \"{outputPath}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
