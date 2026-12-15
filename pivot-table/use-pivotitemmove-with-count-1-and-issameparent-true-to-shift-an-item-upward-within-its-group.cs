// Title: C# example: moving a PivotItem up within its parent group using Aspose.Cells PivotItem.Move
// Common Searches: Aspose.Cells C# move pivot table row item up within same parent | PivotItem.Move(-1, true) usage in Aspose.Cells .NET | Reorder subcategory items in a pivot table with Aspose.Cells | How to shift a pivot item upward in a hierarchical pivot table using Aspose.Cells | C# code to change order of a PivotItem in an Aspose.Cells workbook | Aspose.Cells example for moving a pivot item to the previous position
// Tags: Aspose.Cells PivotItem.Move method example | C# reorder hierarchical pivot items | adjust pivot table row item order Aspose | move pivot item within same parent .NET | pivot table item positioning Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotItemMoveDemo
{
    // The sample creates a workbook, adds hierarchical sample data, builds a pivot table with Category and SubCategory rows, prints the original SubCategory order under "Fruit", locates the "Banana" PivotItem and moves it up one position inside the same parent using Move(-1, true), recalculates the pivot table, displays the updated order, and saves the workbook as PivotItemMoveUpDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 1. Populate sample data with a hierarchical structure:
                //    Category -> SubCategory -> Sales
                // ------------------------------------------------------------
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("SubCategory");
                sheet.Cells["C1"].PutValue("Sales");

                string[,] sampleData = new string[,]
                {
                    {"Fruit",      "Apple",    "100"},
                    {"Fruit",      "Banana",   "150"},
                    {"Fruit",      "Cherry",   "120"},
                    {"Vegetable",  "Carrot",   "80"},
                    {"Vegetable",  "Broccoli", "90"},
                    {"Vegetable",  "Spinach",  "70"},
                    {"Grain",      "Rice",     "200"},
                    {"Grain",      "Wheat",    "180"},
                    {"Grain",      "Barley",   "160"}
                };

                for (int i = 0; i < sampleData.GetLength(0); i++)
                {
                    sheet.Cells[i + 2, 0].PutValue(sampleData[i, 0]); // Category
                    sheet.Cells[i + 2, 1].PutValue(sampleData[i, 1]); // SubCategory
                    sheet.Cells[i + 2, 2].PutValue(double.Parse(sampleData[i, 2])); // Sales
                }

                // ------------------------------------------------------------
                // 2. Add a pivot table that uses the data range A1:C10
                // ------------------------------------------------------------
                int pivotIndex = sheet.PivotTables.Add("=Sheet1!A1:C10", "E3", "PivotDemo");
                PivotTable pivotTable = sheet.PivotTables[pivotIndex];

                // Row fields: Category (first level), SubCategory (second level)
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Category");
                pivotTable.AddFieldToArea(PivotFieldType.Row, "SubCategory");

                // Data field: Sales
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Refresh and calculate the pivot table so that items are populated
                pivotTable.RefreshData();
                pivotTable.CalculateData();

                // ------------------------------------------------------------
                // 3. Show original order of SubCategory items under "Fruit"
                // ------------------------------------------------------------
                Console.WriteLine("Original SubCategory order under 'Fruit':");
                PrintSubCategoryOrder(pivotTable, "Fruit");

                // ------------------------------------------------------------
                // 4. Move a specific sub‑category item upward within its parent
                // ------------------------------------------------------------
                PivotField subCategoryField = pivotTable.RowFields["SubCategory"];
                PivotItemCollection subItems = subCategoryField.PivotItems;

                // Locate the item named "Banana"
                PivotItem bananaItem = subItems["Banana"];
                if (bananaItem == null)
                {
                    Console.WriteLine("Item 'Banana' not found in SubCategory field.");
                }
                else
                {
                    // Move the item up by one position inside the same parent (Fruit)
                    // count < 0 => move up, isSameParent = true => stay within the same parent node
                    bananaItem.Move(-1, true);

                    // Re‑calculate the pivot table after the move operation
                    pivotTable.CalculateData();

                    Console.WriteLine("\nAfter moving 'Banana' up by one position:");
                    PrintSubCategoryOrder(pivotTable, "Fruit");
                }

                // ------------------------------------------------------------
                // 5. Save the workbook
                // ------------------------------------------------------------
                string outputPath = "PivotItemMoveUpDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"\nWorkbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Do not hide failures – report full exception details
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        static void PrintSubCategoryOrder(PivotTable pivotTable, string categoryName)
        {
            // Get the Category field items to identify the parent node index
            PivotField categoryField = pivotTable.RowFields["Category"];
            PivotItemCollection categoryItems = categoryField.PivotItems;

            // Find the index of the requested category
            int parentIndex = -1;
            for (int i = 0; i < categoryItems.Count; i++)
            {
                if (string.Equals(categoryItems[i].Name, categoryName, StringComparison.OrdinalIgnoreCase))
                {
                    parentIndex = i;
                    break;
                }
            }

            if (parentIndex == -1)
            {
                Console.WriteLine($"Category '{categoryName}' not found.");
                return;
            }

            // Get SubCategory field items
            PivotField subCategoryField = pivotTable.RowFields["SubCategory"];
            PivotItemCollection subItems = subCategoryField.PivotItems;

            // List items whose Parent node matches the identified category index.
            // Aspose.Cells does not expose a direct Parent reference, but after a Move
            // operation the PositionInSameParentNode reflects the order within the same parent.
            // We'll simply output all sub‑items together with their PositionInSameParentNode.
            foreach (PivotItem item in subItems)
            {
                Console.WriteLine($"SubCategory: {item.Name}, PositionInSameParentNode: {item.PositionInSameParentNode}");
            }
        }
    }
}
