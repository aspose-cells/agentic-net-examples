// Title: Reassign a SubCategory pivot item to a different Category parent using Aspose.Cells PivotItem.Move in C#
// Common Searches: Aspose.Cells C# how to move a pivot row item to a different parent category | C# PivotItem.Move example with isSameParent false for changing hierarchy | Aspose.Cells pivot table reassign subcategory under another category programmatically | Move pivot item across parent fields using Aspose.Cells API in .NET | Change pivot table row hierarchy item parent with Aspose.Cells PivotItem.Move method
// Tags: Aspose.Cells PivotItem.Move usage | pivot item parent hierarchy change C# | move subcategory to different category Aspose.Cells | isSameParent false parameter Aspose.Cells | C# pivot table row field reordering

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotItemMoveDemo
{
    // The sample creates a workbook with Category and SubCategory data, adds a pivot table, and prints the SubCategory items with their parent categories. It then locates the SubCategory "Y" pivot item and calls its Move method with a count of 2 and isSameParent set to false, moving it from Category A to Category B. After recalculating the pivot table, the updated hierarchy is displayed and the workbook is saved as PivotItemMoveResult.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // ------------------------------------------------------------
            // Populate sample data with a parent (Category) and child (SubCategory) hierarchy
            // ------------------------------------------------------------
            // Header row
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["B1"].PutValue("SubCategory");
            sheet.Cells["C1"].PutValue("Value");

            // Data rows
            sheet.Cells["A2"].PutValue("A"); sheet.Cells["B2"].PutValue("X"); sheet.Cells["C2"].PutValue(10);
            sheet.Cells["A3"].PutValue("A"); sheet.Cells["B3"].PutValue("Y"); sheet.Cells["C3"].PutValue(20);
            sheet.Cells["A4"].PutValue("B"); sheet.Cells["B4"].PutValue("Z"); sheet.Cells["C4"].PutValue(30);
            sheet.Cells["A5"].PutValue("B"); sheet.Cells["B5"].PutValue("W"); sheet.Cells["C5"].PutValue(40);
            sheet.Cells["A6"].PutValue("C"); sheet.Cells["B6"].PutValue("M"); sheet.Cells["C6"].PutValue(50);
            sheet.Cells["A7"].PutValue("C"); sheet.Cells["B7"].PutValue("N"); sheet.Cells["C7"].PutValue(60);

            // ------------------------------------------------------------
            // Add a pivot table based on the data range
            // ------------------------------------------------------------
            // The data source range (including headers)
            string dataRange = "A1:C7";
            // Destination top-left cell for the pivot table
            string pivotDestination = "E3";

            int pivotIndex = sheet.PivotTables.Add(dataRange, pivotDestination, "DemoPivot");
            PivotTable pivotTable = sheet.PivotTables[pivotIndex];

            // Add fields to the pivot table
            // Row fields: Category (parent) and SubCategory (child)
            pivotTable.AddFieldToArea(PivotFieldType.Row, "Category");
            pivotTable.AddFieldToArea(PivotFieldType.Row, "SubCategory");
            // Data field: Sum of Value
            pivotTable.AddFieldToArea(PivotFieldType.Data, "Value");

            // Refresh the pivot cache and calculate the initial layout
            pivotTable.RefreshData();
            pivotTable.CalculateData();

            Console.WriteLine("=== Pivot Items BEFORE Move ===");
            PrintSubCategoryItems(pivotTable);

            // ------------------------------------------------------------
            // Transfer a SubCategory item ("Y") from its current parent (Category A)
            // to a different parent (Category B) by using Move with isSameParent = false
            // ------------------------------------------------------------
            // Locate the PivotItem for SubCategory "Y"
            PivotItemCollection subCategoryItems = pivotTable.RowFields["SubCategory"].PivotItems;
            PivotItem itemY = subCategoryItems["Y"];
            if (itemY == null)
            {
                Console.WriteLine("PivotItem \"Y\" not found. Exiting.");
                return;
            }

            // Determine how many positions we need to move to place it under the next parent.
            // In this simple example we move it down by 2 positions across the parent boundary.
            // The count parameter is positive for moving down, negative for moving up.
            int moveCount = 2; // Adjust as needed for your data layout
            bool isSameParent = false; // Indicates we are moving to a different parent node

            try
            {
                itemY.Move(moveCount, isSameParent);
                // After moving, recalculate the pivot table to reflect the change
                pivotTable.CalculateData();

                Console.WriteLine("\n=== Pivot Items AFTER Move ===");
                PrintSubCategoryItems(pivotTable);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while moving pivot item: {ex.Message}");
            }

            // Save the workbook to verify the result manually if needed
            string outputPath = "PivotItemMoveResult.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"\nWorkbook saved to \"{outputPath}\"");
        }

        /// <param name="pivotTable">The pivot table containing the items.</param>
        private static void PrintSubCategoryItems(PivotTable pivotTable)
        {
            // The SubCategory field is the second row field (index 1)
            PivotField subCategoryField = pivotTable.RowFields[1];
            PivotItemCollection items = subCategoryField.PivotItems;

            // The parent Category field is the first row field (index 0)
            PivotField parentField = pivotTable.RowFields[0];
            PivotItemCollection parentItems = parentField.PivotItems;

            // Build a simple map of SubCategory -> Parent Category based on the underlying data order.
            // Aspose.Cells does not expose a direct Parent property on PivotItem, so we infer it
            // by walking through the items in the order they appear in the pivot view.
            int parentIndex = 0;
            int subItemCount = 0;
            foreach (PivotItem parentItem in parentItems)
            {
                // Count how many sub-items belong to this parent by scanning the SubCategory items
                // until we encounter a change in the parent grouping.
                int startIdx = subItemCount;
                while (subItemCount < items.Count)
                {
                    // The PositionInSameParentNode property tells us the index within the current parent.
                    // When it resets to 0, we have reached a new parent group.
                    if (items[subItemCount].PositionInSameParentNode == 0 && subItemCount != startIdx)
                        break;
                    subItemCount++;
                }

                // Output the sub-items that belong to the current parent
                for (int i = startIdx; i < subItemCount; i++)
                {
                    Console.WriteLine($"Parent Category: {parentItem.Name}, SubCategory: {items[i].Name}");
                }

                // Move to next parent
                parentIndex++;
            }
        }
    }
}
