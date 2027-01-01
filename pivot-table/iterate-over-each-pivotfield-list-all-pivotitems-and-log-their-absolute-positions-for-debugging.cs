// Title: Iterate through all PivotFields in a PivotTable and log each PivotItem’s PositionInSameParentNode using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells how to list pivot items and their order in a PivotTable | Aspose.Cells .NET iterate over PivotFields to debug item positions | retrieve PositionInSameParentNode for each PivotItem with Aspose.Cells C# | programmatically log pivot item indices in Aspose.Cells pivot tables | debugging Aspose.Cells PivotTable field collections in C#
// Tags: aspocells-pivot-item-enumeration | csharp-pivotfield-iteration-aspocells | aspocells-positioninsameparentnode-logging | debug-pivottable-aspocells-net | enumerate-pivotfields-aspocells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The example creates a workbook, populates it with sample data, adds a PivotTable, and then iterates over the Row, Column, Data, and Page field collections. For each PivotField it prints the field name, total item count, and for every PivotItem outputs its name together with the PositionInSameParentNode value, helping developers debug item ordering. Finally, the workbook is saved as PivotDebugOutput.xlsx.
class Program
{
    static void Main()
    {
        // ------------------------------------------------------------
        // 1. Create a workbook and fill it with sample data
        // ------------------------------------------------------------
        Workbook workbook = new Workbook();
        Worksheet worksheet = workbook.Worksheets[0];
        Cells cells = worksheet.Cells;

        // Header row
        cells["A1"].PutValue("Category");
        cells["B1"].PutValue("SubCategory");
        cells["C1"].PutValue("Amount");

        // Sample rows
        string[] categories   = { "A", "A", "B", "B", "C", "C" };
        string[] subCategories = { "X", "Y", "X", "Y", "X", "Y" };
        int[]    amounts      = { 10, 20, 30, 40, 50, 60 };

        for (int i = 0; i < categories.Length; i++)
        {
            cells[i + 1, 0].PutValue(categories[i]);
            cells[i + 1, 1].PutValue(subCategories[i]);
            cells[i + 1, 2].PutValue(amounts[i]);
        }

        // ------------------------------------------------------------
        // 2. Add a PivotTable based on the data range
        // ------------------------------------------------------------
        int pivotIndex = worksheet.PivotTables.Add("=Sheet1!A1:C7", "E3", "DemoPivot");
        PivotTable pivotTable = worksheet.PivotTables[pivotIndex];

        // Add fields to the PivotTable
        pivotTable.AddFieldToArea(PivotFieldType.Row, "Category");
        pivotTable.AddFieldToArea(PivotFieldType.Column, "SubCategory");
        pivotTable.AddFieldToArea(PivotFieldType.Data, "Amount");

        // Refresh cache and calculate the PivotTable
        pivotTable.RefreshData();
        pivotTable.CalculateData();

        // ------------------------------------------------------------
        // 3. Iterate over each PivotField, list all PivotItems,
        //    and log their positions for debugging
        // ------------------------------------------------------------
        Console.WriteLine("=== PivotTable Fields and Items Debug Output ===");

        // Helper to process a collection of fields (Row, Column, Data, Page)
        void ProcessFieldCollection(PivotFieldCollection fields, string areaName)
        {
            for (int i = 0; i < fields.Count; i++)
            {
                PivotField field = fields[i];
                Console.WriteLine($"Area: {areaName}, Field Index: {i}, Field Name: {field.Name}");
                Console.WriteLine($"  Total Items: {field.PivotItems.Count}");

                foreach (PivotItem item in field.PivotItems)
                {
                    // Absolute position is not directly exposed by the API.
                    // The most relevant positional information is PositionInSameParentNode,
                    // which indicates the item's order within its parent node.
                    Console.WriteLine($"    Item Name: {item.Name}, PositionInSameParentNode: {item.PositionInSameParentNode}");
                }
            }
        }

        // Process each area of the PivotTable
        ProcessFieldCollection(pivotTable.RowFields,    "Row");
        ProcessFieldCollection(pivotTable.ColumnFields, "Column");
        ProcessFieldCollection(pivotTable.DataFields,   "Data");
        ProcessFieldCollection(pivotTable.PageFields,   "Page");

        // ------------------------------------------------------------
        // 4. Save the workbook (optional, for visual verification)
        // ------------------------------------------------------------
        workbook.Save("PivotDebugOutput.xlsx");
    }
}
