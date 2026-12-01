// Title: How to set PivotItem.Position to reorder a row field after RefreshData and CalculateData using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set pivot row item position after RefreshData | move a specific PivotItem to first position in an Aspose.Cells pivot table | reorder pivot table row items programmatically with Aspose.Cells .NET | change order of pivot field items after CalculateData in C# | example of setting PivotItem.Position index in Aspose.Cells
// Tags: Aspose.Cells set PivotItem.Position | pivot table row item reordering .NET | RefreshData before pivot item ordering | CalculateData after changing PivotItem position | C# programmatic pivot item index

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotItemPositionDemo
{
    // The example creates a workbook, adds sample data, builds a pivot table, refreshes and calculates the pivot cache, retrieves the row field's PivotItem collection, finds the "Grain" item, sets its Position to 0 to move it to the first slot, recalculates the pivot table to apply the new order, and saves the file as PivotItemPositionDemo.xlsx.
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

                // 3. Add a pivot table that uses the data range A1:B6
                // Place the pivot table starting at cell D3
                int pivotIndex = sheet.PivotTables.Add("=Sheet1!A1:B6", "D3", "PivotTable1");
                PivotTable pivotTable = sheet.PivotTables[pivotIndex];

                // 4. Configure the pivot table fields
                // Row field: Category
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Category");
                // Data field: Sum of Amount
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Amount");

                // 5. Refresh the pivot cache from the source data and calculate the pivot table
                pivotTable.RefreshData();
                pivotTable.CalculateData();

                // 6. Access the PivotItem collection for the Row field (Category)
                PivotField rowField = pivotTable.RowFields[0];
                PivotItemCollection items = rowField.PivotItems;

                Console.WriteLine("Pivot items before reordering:");
                foreach (PivotItem item in items)
                {
                    Console.WriteLine($"  Name = {item.Name}, Position = {item.Position}");
                }

                // 7. Set a specific Position for a pivot item.
                // Example: Move the item "Grain" to the first position (index 0)
                // Find the item by name
                PivotItem grainItem = null;
                foreach (PivotItem item in items)
                {
                    if (item.Name.Equals("Grain", StringComparison.OrdinalIgnoreCase))
                    {
                        grainItem = item;
                        break;
                    }
                }

                if (grainItem == null)
                {
                    Console.WriteLine("Error: Pivot item 'Grain' not found.");
                }
                else
                {
                    // Set the Position property. Valid range is 0 .. items.Count-1
                    grainItem.Position = 0;

                    // After changing Position, recalculate the pivot table to apply the new order
                    pivotTable.CalculateData();

                    Console.WriteLine("\nPivot items after setting Position of 'Grain' to 0:");
                    foreach (PivotItem item in items)
                    {
                        Console.WriteLine($"  Name = {item.Name}, Position = {item.Position}");
                    }
                }

                // 8. Save the workbook to a file
                string outputPath = "PivotItemPositionDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"\nWorkbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Do not hide failures – output the full exception details
                Console.WriteLine("An exception occurred:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}
