// Title: Read the absolute Position of a row field PivotItem in an Aspose.Cells pivot table (C#)
// Common Searches: C# Aspose.Cells get pivot item position in row field | How to access PivotItem.Position property with Aspose.Cells .NET | Retrieve first row field item index from Aspose.Cells pivot table | Aspose.Cells read absolute index of a pivot item in C# | Get pivot item name and position from row field using Aspose.Cells
// Tags: Aspose.Cells retrieve pivot item position | C# read row field pivot item index | Aspose.Cells pivot table item absolute position | access PivotItem.Position property | Aspose.Cells pivot item enumeration

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotItemPositionDemo
{
    // The example creates a workbook, adds sample data, builds a pivot table with "Category" as a row field, then accesses the first PivotItem of that row field, reads its Position (absolute index) and prints the item name and position before saving the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and populate it with sample data.
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Header row
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Amount");

                // Sample data rows
                sheet.Cells["A2"].PutValue("Fruit");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["A3"].PutValue("Vegetable");
                sheet.Cells["B3"].PutValue(80);
                sheet.Cells["A4"].PutValue("Fruit");
                sheet.Cells["B4"].PutValue(150);
                sheet.Cells["A5"].PutValue("Grain");
                sheet.Cells["B5"].PutValue(60);

                // ------------------------------------------------------------
                // 2. Add a pivot table based on the data range.
                // ------------------------------------------------------------
                // The data range includes the header row.
                string dataRange = "A1:B5";
                // Place the pivot table starting at cell E3.
                int pivotIndex = sheet.PivotTables.Add(dataRange, "E3", "DemoPivot");
                PivotTable pivotTable = sheet.PivotTables[pivotIndex];

                // Add the "Category" column as a row field (index 0).
                pivotTable.AddFieldToArea(PivotFieldType.Row, 0);
                // Add the "Amount" column as a data field (index 1).
                pivotTable.AddFieldToArea(PivotFieldType.Data, 1);

                // Refresh the pivot cache and calculate the pivot data.
                pivotTable.RefreshData();
                pivotTable.CalculateData();

                // ------------------------------------------------------------
                // 3. Retrieve a PivotItem from the row field.
                // ------------------------------------------------------------
                if (pivotTable.RowFields.Count == 0)
                {
                    Console.WriteLine("The pivot table does not contain any row fields.");
                    return;
                }

                // Get the first (and only) row field.
                PivotField rowField = pivotTable.RowFields[0];

                // Ensure the field has pivot items.
                PivotItemCollection items = rowField.PivotItems;
                if (items == null || items.Count == 0)
                {
                    Console.WriteLine("The selected row field does not contain any pivot items.");
                    return;
                }

                // For demonstration, retrieve the first pivot item.
                // You could also retrieve by name, e.g., items["Fruit"].
                PivotItem pivotItem = items[0];

                // ------------------------------------------------------------
                // 4. Read the absolute Position property of the PivotItem.
                // ------------------------------------------------------------
                int absolutePosition = pivotItem.Position;
                Console.WriteLine($"Pivot Item Name: {pivotItem.Name}");
                Console.WriteLine($"Absolute Position (index among all items of the field): {absolutePosition}");

                // ------------------------------------------------------------
                // 5. Save the workbook (optional, to verify the pivot table).
                // ------------------------------------------------------------
                string outputPath = "PivotItemPositionDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Any unexpected errors are reported here.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
