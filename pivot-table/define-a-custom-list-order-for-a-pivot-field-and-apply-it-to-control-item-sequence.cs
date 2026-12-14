// Title: Apply a custom list order to a PivotTable row field using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells set custom order for pivot table row items | Using PositionInSameParentNode to reorder SubCategory items in an Aspose.Cells pivot | Apply predefined item sequence to a pivot field with Aspose.Cells .NET | How to control row field item order in a generated PivotTable using Aspose.Cells | Custom sorting of pivot table rows in C# with Aspose.Cells example
// Tags: custom pivot row item ordering Aspose.Cells | PositionInSameParentNode C# | pivot table custom list order .NET | Aspose.Cells reorder pivot items | apply custom sequence to pivot field

using System;
using System.Linq;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace CustomPivotListOrderDemo
{
    // The example creates a workbook with sample sales data, adds a PivotTable, defines a custom ordering array for the SubCategory row field, assigns each PivotItem's PositionInSameParentNode based on that array, recalculates the pivot, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet (data source)
                Workbook workbook = new Workbook();
                Worksheet dataSheet = workbook.Worksheets[0];
                Cells cells = dataSheet.Cells;

                // Populate sample data
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("SubCategory");
                cells["C1"].PutValue("Sales");

                string[,] data = new string[,]
                {
                    { "Fruit", "Apple",  "120" },
                    { "Fruit", "Banana", "80"  },
                    { "Fruit", "Cherry", "150" },
                    { "Vegetable", "Carrot", "90" },
                    { "Vegetable", "Broccoli", "70" },
                    { "Vegetable", "Spinach", "60" },
                    { "Grain", "Rice", "200" },
                    { "Grain", "Wheat", "180" },
                    { "Grain", "Barley", "140" }
                };

                for (int i = 0; i < data.GetLength(0); i++)
                {
                    int row = i + 2; // start from row 2 (A2)
                    cells[$"A{row}"].PutValue(data[i, 0]);
                    cells[$"B{row}"].PutValue(data[i, 1]);
                    cells[$"C{row}"].PutValue(double.Parse(data[i, 2]));
                }

                // Add a new worksheet for the pivot table
                Worksheet pivotSheet = workbook.Worksheets.Add("PivotTable");

                // Define the source range (including header)
                string sourceRange = $"=Sheet1!A1:C{data.GetLength(0) + 1}";

                // Add the pivot table at cell E3 on the pivot sheet
                int pivotIndex = pivotSheet.PivotTables.Add(sourceRange, "E3", "SalesPivot");
                PivotTable pivotTable = pivotSheet.PivotTables[pivotIndex];

                // Add fields to the pivot table
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Category");
                pivotTable.AddFieldToArea(PivotFieldType.Row, "SubCategory");
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Refresh data using the recommended API
                pivotTable.PivotCache.Refresh();
                pivotTable.CalculateData();

                // ------------------------------------------------------------
                // Define a custom list order for the SubCategory field.
                // ------------------------------------------------------------
                string[] customOrder = new string[]
                {
                    "Carrot", "Apple", "Rice", "Banana", "Broccoli",
                    "Wheat", "Cherry", "Spinach", "Barley"
                };

                // Apply the custom order using PositionInSameParentNode.
                // This property works within the same parent node (i.e., under each Category).
                PivotField subCategoryField = pivotTable.RowFields["SubCategory"];
                PivotItemCollection subItems = subCategoryField.PivotItems;

                int position = 1;

                // First, set positions for items that appear in the custom list.
                foreach (string name in customOrder)
                {
                    // Find the pivot item with the matching name.
                    PivotItem item = subItems.FirstOrDefault(pi => pi.Name == name);
                    if (item != null)
                    {
                        item.PositionInSameParentNode = position;
                        position++;
                    }
                }

                // Then, assign positions to any remaining items that were not in the custom list.
                foreach (PivotItem item in subItems)
                {
                    if (item.PositionInSameParentNode == 0)
                    {
                        item.PositionInSameParentNode = position;
                        position++;
                    }
                }

                // Recalculate the pivot table to reflect the new ordering
                pivotTable.CalculateData();

                // Save the workbook
                string outputPath = "CustomPivotListOrderDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'. Custom list order applied to SubCategory field.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
