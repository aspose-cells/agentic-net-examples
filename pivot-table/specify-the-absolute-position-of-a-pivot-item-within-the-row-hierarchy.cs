// Title: Reorder subcategory items to specific positions in a pivot table using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# move pivot subcategory to first position | How to set absolute position of a pivot item in a .NET workbook | Programmatically change order of row field items in Aspose.Cells pivot table | PivotItem.Move offset example for row hierarchy in C# | Reorder items within a pivot row hierarchy using Aspose.Cells
// Tags: Aspose.Cells pivot item absolute positioning | C# pivot table item reorder using Move | Aspose.Cells PositionInSameParentNode property | PivotItem.Move offset true parameter | Aspose.Cells subcategory ordering in row fields

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotItemPositionDemo
{
    // The example creates a workbook with Category, SubCategory, and Amount data, builds a pivot table on the Category and SubCategory fields, and then reorders SubCategory items within each Category to exact absolute positions. It calculates the offset between the current and target positions and calls PivotItem.Move(offset, true) for each item, refreshes the pivot, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and a data worksheet
                Workbook workbook = new Workbook();
                Worksheet dataSheet = workbook.Worksheets[0];
                dataSheet.Name = "Data";

                // Header row
                dataSheet.Cells["A1"].PutValue("Category");
                dataSheet.Cells["B1"].PutValue("SubCategory");
                dataSheet.Cells["C1"].PutValue("Amount");

                // Sample data (Category -> SubCategory -> Amount)
                string[,] rows = new string[,]
                {
                    { "Fruit",   "Apple",   "50" },
                    { "Fruit",   "Banana",  "30" },
                    { "Fruit",   "Orange",  "20" },
                    { "Veg",     "Carrot",  "40" },
                    { "Veg",     "Tomato",  "35" },
                    { "Veg",     "Pepper",  "25" },
                    { "Grain",   "Rice",    "60" },
                    { "Grain",   "Wheat",   "55" }
                };

                // Populate the data sheet
                for (int i = 0; i < rows.GetLength(0); i++)
                {
                    int rowIndex = i + 2; // start from row 2 (A2)
                    dataSheet.Cells[rowIndex, 0].PutValue(rows[i, 0]); // Category
                    dataSheet.Cells[rowIndex, 1].PutValue(rows[i, 1]); // SubCategory
                    dataSheet.Cells[rowIndex, 2].PutValue(Convert.ToDouble(rows[i, 2])); // Amount
                }

                // Add a worksheet for the pivot table
                Worksheet pivotSheet = workbook.Worksheets.Add("PivotTable");

                // Define the source range for the pivot table
                string sourceRange = $"=Data!A1:C{rows.GetLength(0) + 1}";

                // Add the pivot table at cell A3
                int pivotIndex = pivotSheet.PivotTables.Add(sourceRange, "A3", "SalesPivot");
                PivotTable pivotTable = pivotSheet.PivotTables[pivotIndex];

                // Configure the pivot table: rows = Category, SubCategory; data = Sum of Amount
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Category");
                pivotTable.AddFieldToArea(PivotFieldType.Row, "SubCategory");
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Amount");

                // Refresh and calculate so that pivot items are generated
                pivotTable.RefreshData();
                pivotTable.CalculateData();

                // --------------------------------------------------------------
                // Reorder SubCategory items within each Category using Move()
                // --------------------------------------------------------------

                // Get the SubCategory field (second row field)
                PivotField subCategoryField = pivotTable.RowFields["SubCategory"];
                PivotItemCollection subItems = subCategoryField.PivotItems;

                // Helper to move an item to an absolute position within its parent node
                void MoveToPosition(string itemName, int targetPosition)
                {
                    PivotItem item = subItems[itemName];
                    if (item == null)
                    {
                        Console.WriteLine($"Warning: Pivot item \"{itemName}\" not found.");
                        return;
                    }

                    int currentPos = item.PositionInSameParentNode;
                    int offset = targetPosition - currentPos;
                    if (offset != 0)
                    {
                        // Move the item by the calculated offset within the same parent
                        item.Move(offset, true);
                    }
                }

                // Reorder Fruit sub‑items: Orange, Apple, Banana
                MoveToPosition("Orange", 0);
                MoveToPosition("Apple", 1);
                MoveToPosition("Banana", 2);

                // Reorder Veg sub‑items: Pepper, Carrot, Tomato
                MoveToPosition("Pepper", 0);
                MoveToPosition("Carrot", 1);
                MoveToPosition("Tomato", 2);

                // Reorder Grain sub‑items: Wheat, Rice
                MoveToPosition("Wheat", 0);
                MoveToPosition("Rice", 1);

                // Recalculate the pivot table to reflect the new order
                pivotTable.CalculateData();

                // Save the workbook
                string outputPath = "PivotItemPositionDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
