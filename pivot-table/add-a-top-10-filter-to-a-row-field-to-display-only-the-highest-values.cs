using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsTop10FilterDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the resulting workbook will be saved
            const string outputPath = "Top10FilterPivot.xlsx";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sample data for the pivot table
                //    Columns: Category, Item, Amount
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Item");
                sheet.Cells["C1"].PutValue("Amount");

                string[] categories = { "Fruit", "Fruit", "Fruit", "Vegetable", "Vegetable", "Vegetable", "Beverage", "Beverage", "Beverage" };
                string[] items = { "Apple", "Banana", "Orange", "Carrot", "Broccoli", "Spinach", "Tea", "Coffee", "Juice" };
                double[] amounts = { 1200, 850, 950, 400, 300, 250, 600, 1100, 750 };

                for (int i = 0; i < categories.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2 (1‑based)
                    sheet.Cells[$"A{row}"].PutValue(categories[i]);
                    sheet.Cells[$"B{row}"].PutValue(items[i]);
                    sheet.Cells[$"C{row}"].PutValue(amounts[i]);
                }

                // 3. Add a pivot table covering the data range
                //    Destination top‑left cell is E3 (zero‑based row 2, column 4)
                string sourceRange = "A1:C10"; // includes header row + 9 data rows
                var options = new PivotTableCreateOptions { IsXlsClassic = true };
                PivotTable pivot = sheet.PivotTables.Add(sourceRange, 2, 4, options);
                pivot.Name = "SalesPivot";

                // 4. Configure the pivot table fields
                //    Row field: Category
                //    Data field: Amount (sum)
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

                // 5. Apply a Top 10 filter on the row field (Category)
                //    Show the 10 highest categories by the aggregated Amount.
                PivotField rowField = pivot.RowFields[0];
                // FilterTop10(itemCount, filterType, isTop, percent)
                // Using PivotFilterType.Sum for aggregation, not a percentage filter.
                rowField.FilterTop10(10, PivotFilterType.Sum, true, 0);

                // 6. Refresh the pivot cache and calculate the pivot data
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // 7. Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the pivot table with Top 10 filter:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}