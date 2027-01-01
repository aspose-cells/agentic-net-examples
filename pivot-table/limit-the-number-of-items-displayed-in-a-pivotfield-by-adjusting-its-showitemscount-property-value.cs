// Title: How to display only the top N items in a PivotTable row field using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# limit pivot row field items to top 3 | Set AutoShowCount on PivotField in Aspose.Cells .NET example | Show only selected number of categories in an Aspose.Cells pivot table | C# code to restrict PivotTable row items count using Aspose.Cells | How to use AutoShowField together with AutoShowCount in Aspose.Cells
// Tags: PivotField AutoShowCount Aspose.Cells | limit pivot row items .NET | top N categories pivot table Aspose | refresh pivot cache Aspose.Cells | calculate pivot data Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotFieldShowItemsCountDemo
{
    // The example creates a workbook, populates it with sample sales data, adds a pivot table, and places the 'Category' field in the row area. It then limits the row field to the top three categories by setting AutoShowCount to 3 (AutoShowField = -1), refreshes the pivot cache, calculates the pivot data, and saves the result as PivotField_ShowItemsCount.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // -----------------------------------------------------------------
                // 2. Populate sample data that will be used as the pivot cache.
                // -----------------------------------------------------------------
                // Header row
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Product");
                cells["C1"].PutValue("Sales");

                // Data rows (more than 10 items to demonstrate limiting)
                string[] categories = {
                    "Beverages", "Beverages", "Beverages", "Beverages", "Beverages",
                    "Snacks", "Snacks", "Snacks", "Snacks", "Snacks",
                    "Stationery", "Stationery", "Stationery", "Stationery", "Stationery"
                };
                string[] products = {
                    "Tea", "Coffee", "Juice", "Soda", "Water",
                    "Chips", "Cookies", "Nuts", "Popcorn", "Crackers",
                    "Pen", "Pencil", "Notebook", "Eraser", "Marker"
                };
                double[] sales = {
                    1200, 1500, 800, 950, 400,
                    600, 750, 500, 300, 450,
                    200, 180, 350, 120, 210
                };

                for (int i = 0; i < categories.Length; i++)
                {
                    int row = i + 2; // start from row 2 (A2)
                    cells[$"A{row}"].PutValue(categories[i]);
                    cells[$"B{row}"].PutValue(products[i]);
                    cells[$"C{row}"].PutValue(sales[i]);
                }

                // -----------------------------------------------------------------
                // 3. Add a PivotTable based on the data range.
                // -----------------------------------------------------------------
                // Define the source data range (A1:C16)
                string sourceRange = "A1:C16";

                // Destination top‑left cell for the pivot table
                string destination = "E3";

                // Add the pivot table to the worksheet (using the obsolete overload is acceptable; it only generates a warning)
                int pivotIndex = sheet.PivotTables.Add(sourceRange, destination, "SalesPivot");
                PivotTable pivotTable = sheet.PivotTables[pivotIndex];

                // -----------------------------------------------------------------
                // 4. Configure the pivot fields.
                // -----------------------------------------------------------------
                // Row field – Category
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Category");

                // Column field – Product
                pivotTable.AddFieldToArea(PivotFieldType.Column, "Product");

                // Data field – Sales (sum)
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Sales");

                // -----------------------------------------------------------------
                // 5. Limit the number of items displayed for the Row field.
                // -----------------------------------------------------------------
                // Access the first (and only) row field
                PivotField rowField = pivotTable.RowFields[0];

                // Show only the top 3 categories.
                // Use AutoShowCount to limit the number of visible items.
                rowField.AutoShowCount = 3;
                // -1 means the field itself is used for the auto‑show calculation.
                rowField.AutoShowField = -1;

                // -----------------------------------------------------------------
                // 6. Refresh the pivot cache and calculate the pivot data.
                // -----------------------------------------------------------------
                // RefreshData() is obsolete; use the PivotCache instead.
                pivotTable.PivotCache.Refresh();
                pivotTable.CalculateData();

                // -----------------------------------------------------------------
                // 7. Save the workbook.
                // -----------------------------------------------------------------
                string outFile = "PivotField_ShowItemsCount.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outFile}'.");
                Console.WriteLine("The Row field now displays only the top 3 categories.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
