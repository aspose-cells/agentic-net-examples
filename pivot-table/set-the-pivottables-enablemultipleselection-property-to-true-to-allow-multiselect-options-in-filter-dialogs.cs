// Title: How to enable multi‑select filter dialogs in an Aspose.Cells PivotTable using C#
// Common Searches: Aspose.Cells C# enable multi select filter dialog for PivotTable | Set AllowMultipleFiltersPerField to true in Aspose.Cells PivotTable example | Create PivotTable with multiple filter selection enabled using Aspose.Cells for .NET | Refresh pivot cache after changing AllowMultipleFiltersPerField property in C# | Save Excel file with PivotTable that allows multiple filter selections using Aspose.Cells
// Tags: aspocells pivottable enable multiple filters | c# set allowmultiplefiltersperfield | excel pivot multi-select filter aspocells | refresh pivot cache after property change | pivot table creation options aspocells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace EnableMultipleSelectionDemo
{
    // The sample creates a new workbook, populates it with sales data, adds a PivotTable at cell A10 using Aspose.Cells, assigns row, column, and data fields, enables multi‑select filter dialogs by setting AllowMultipleFiltersPerField to true, refreshes the pivot cache, calculates the data, and saves the workbook as EnableMultipleSelectionPivot.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate sample data for the pivot table
                // Header row
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Product");
                cells["C1"].PutValue("Sales");

                // Data rows
                string[,] data = new string[,]
                {
                    { "Fruit", "Apple",  "1200" },
                    { "Fruit", "Banana", "800"  },
                    { "Fruit", "Orange", "1500" },
                    { "Vegetable", "Carrot", "600" },
                    { "Vegetable", "Broccoli", "700" },
                    { "Beverage", "Tea", "400" },
                    { "Beverage", "Coffee", "900" }
                };

                for (int i = 0; i < data.GetLength(0); i++)
                {
                    cells[i + 2, 0].PutValue(data[i, 0]); // Category
                    cells[i + 2, 1].PutValue(data[i, 1]); // Product
                    cells[i + 2, 2].PutValue(Convert.ToDouble(data[i, 2])); // Sales
                }

                // Define the source range for the pivot table
                string sourceRange = "A1:C8";

                // Create pivot table using the non‑obsolete overload
                PivotTableCreateOptions options = new PivotTableCreateOptions();
                // Destination top‑left cell is A10 (row index 9, column index 0)
                PivotTable pivot = sheet.PivotTables.Add(sourceRange, 9, 0, options);

                // Add fields to the pivot table
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Column, "Product");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Enable multiple selection in filter dialogs
                pivot.AllowMultipleFiltersPerField = true;

                // Refresh the pivot cache and calculate the data
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // Save the workbook
                string outputPath = "EnableMultipleSelectionPivot.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
