// Title: Reorder a PivotTable row item two positions forward within the same parent using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells how to move a pivot row item forward by two positions | using PivotItem.Move to reorder items in a PivotTable with Aspose.Cells .NET | shift pivot table row field items programmatically in C# Aspose.Cells | Aspose.Cells example moving first pivot item two spots down the list | change order of PivotTable row items without recreating the table in .NET
// Tags: Aspose.Cells PivotItem.Move | reorder pivot row items C# | pivot table item ordering Aspose.Cells | move pivot item within same parent .NET | shift pivot item positions C#

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotItemMoveDemo
{
    // The sample creates a workbook, adds sample data, builds a PivotTable, and then uses the PivotItem.Move method to move the first row field item two positions forward within the same parent node, recalculates the table, and saves the result as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the pivot table
                // Header row
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");

                // Data rows (5 distinct categories)
                sheet.Cells["A2"].PutValue("Alpha");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["A3"].PutValue("Beta");
                sheet.Cells["B3"].PutValue(20);
                sheet.Cells["A4"].PutValue("Gamma");
                sheet.Cells["B4"].PutValue(30);
                sheet.Cells["A5"].PutValue("Delta");
                sheet.Cells["B5"].PutValue(40);
                sheet.Cells["A6"].PutValue("Epsilon");
                sheet.Cells["B6"].PutValue(50);

                // Add a pivot table based on the data range A1:B6
                // Place the pivot table starting at cell D3
                int pivotIndex = sheet.PivotTables.Add("=A1:B6", "D3", "DemoPivot");
                PivotTable pivotTable = sheet.PivotTables[pivotIndex];

                // Add the "Category" field to the Row area and "Value" to the Data area
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Category");
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Value");

                // Refresh and calculate the pivot table to materialize items
                pivotTable.RefreshData();
                pivotTable.CalculateData();

                // Access the row field's pivot items collection
                PivotField rowField = pivotTable.RowFields["Category"];
                PivotItemCollection items = rowField.PivotItems;

                // Display original order of pivot items
                Console.WriteLine("Original Pivot Item Order:");
                foreach (PivotItem pi in items)
                {
                    Console.WriteLine($" - {pi.Name}");
                }

                // Ensure there are enough items to move two positions forward
                if (items.Count < 3)
                {
                    Console.WriteLine("Not enough pivot items to perform a two‑position move.");
                }
                else
                {
                    // Move the first item two positions forward within the same parent node
                    // count > 0 moves the item down; true indicates same parent node
                    items[0].Move(2, true);
                    Console.WriteLine($"\nMoved pivot item \"{items[0].Name}\" two positions forward within the same parent node.");
                }

                // Recalculate after moving items to reflect the new order
                pivotTable.CalculateData();

                // Display new order of pivot items
                Console.WriteLine("\nNew Pivot Item Order:");
                foreach (PivotItem pi in items)
                {
                    Console.WriteLine($" - {pi.Name}");
                }

                // Save the workbook to a file
                string outputPath = "PivotItemMoveResult.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the pivot item move operation:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
