// Title: Collapse specific PivotTable row items in Aspose.Cells using C# by setting IsExpanded or IsDetailHidden to false
// Common Searches: C# Aspose.Cells collapse subcategory pivot items programmatically | set PivotItem.IsExpanded false Aspose.Cells example | hide detail rows in Aspose.Cells pivot table using IsDetailHidden | iterate PivotItem collection to collapse rows in Aspose.Cells C# | Aspose.Cells pivot table collapse all row items code sample
// Tags: Aspose.Cells pivot item collapse C# | PivotItem IsDetailHidden property | programmatic pivot row hiding Aspose.Cells | loop through PivotItem objects Aspose.Cells | control pivot item expansion Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotItemCollapseDemo
{
    // The example creates a workbook, adds a PivotTable, and then iterates the SubCategory PivotItems, collapsing each by setting the IsDetailHidden (or IsExpanded in newer SDKs) property to false, recalculates the pivot, and saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and populate it with sample data
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Sample data
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("SubCategory");
                sheet.Cells["C1"].PutValue("Amount");

                sheet.Cells["A2"].PutValue("Fruit");
                sheet.Cells["B2"].PutValue("Apple");
                sheet.Cells["C2"].PutValue(120);

                sheet.Cells["A3"].PutValue("Fruit");
                sheet.Cells["B3"].PutValue("Banana");
                sheet.Cells["C3"].PutValue(80);

                sheet.Cells["A4"].PutValue("Vegetable");
                sheet.Cells["B4"].PutValue("Carrot");
                sheet.Cells["C4"].PutValue(50);

                sheet.Cells["A5"].PutValue("Vegetable");
                sheet.Cells["B5"].PutValue("Broccoli");
                sheet.Cells["C5"].PutValue(70);

                // -----------------------------------------------------------------
                // 2. Add a PivotTable based on the data range
                // -----------------------------------------------------------------
                // The data range includes the header row
                int pivotIndex = sheet.PivotTables.Add("A1:C5", "E3", "DemoPivot");
                PivotTable pivotTable = sheet.PivotTables[pivotIndex];

                // Add fields: Category (row), SubCategory (row), Amount (data)
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Category");
                pivotTable.AddFieldToArea(PivotFieldType.Row, "SubCategory");
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Amount");

                // Refresh and calculate the pivot table so that items are generated
                pivotTable.RefreshData();
                pivotTable.CalculateData();

                // -----------------------------------------------------------------
                // 3. Collapse specific PivotItems
                // -----------------------------------------------------------------
                // In this example we collapse all SubCategory items.
                // The PivotItem class does not expose an IsExpanded property in older
                // versions of Aspose.Cells. The equivalent behaviour is achieved by
                // setting IsDetailHidden (or the obsolete IsHideDetail) to true.
                // If a newer version provides IsExpanded, the same line can be used.
                PivotField subCategoryField = pivotTable.RowFields["SubCategory"];
                PivotItemCollection subItems = subCategoryField.PivotItems;

                Console.WriteLine($"Total SubCategory items before collapse: {subItems.Count}");

                foreach (PivotItem item in subItems)
                {
                    // Collapse the item
                    // Preferred property (newer SDKs):
                    // item.IsExpanded = false;

                    // Backward‑compatible property:
                    item.IsDetailHidden = true;   // hides the detail, effectively collapsing the item

                    Console.WriteLine($"Collapsed PivotItem: {item.Name}");
                }

                // Re‑calculate after changing the collapse state
                pivotTable.CalculateData();

                // -----------------------------------------------------------------
                // 4. Save the workbook
                // -----------------------------------------------------------------
                string outputPath = "PivotItemCollapseDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
