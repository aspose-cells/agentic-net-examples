using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace ShowHiddenPivotColumn
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sample data for the pivot table
                // Header row
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Year");
                sheet.Cells["C1"].PutValue("Sales");

                // Data rows
                string[] products = { "Apple", "Banana", "Cherry", "Date" };
                int[] years = { 2020, 2021 };
                Random rnd = new Random();

                int row = 1;
                foreach (var product in products)
                {
                    foreach (var year in years)
                    {
                        sheet.Cells[row, 0].PutValue(product);
                        sheet.Cells[row, 1].PutValue(year);
                        sheet.Cells[row, 2].PutValue(rnd.Next(50, 200));
                        row++;
                    }
                }

                // 3. Add a pivot table to the worksheet
                PivotTableCollection pivots = sheet.PivotTables;

                // Data range covers A1:C(1+products.Length*years.Length)
                int dataRows = products.Length * years.Length + 1;
                string dataRange = $"Sheet1!A1:C{dataRows}";

                // Destination cell for the pivot table is A10
                int pivotIndex = pivots.Add(dataRange, "A10", "SalesPivot");
                PivotTable pivot = pivots[pivotIndex];

                // 4. Add fields to the pivot table (initially hide the column field by not adding it)
                pivot.AddFieldToArea(PivotFieldType.Row, "Product");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Refresh cache and calculate while the column field is not present
                pivot.RefreshData();
                pivot.CalculateData();

                // Save workbook with the column field hidden (i.e., not added)
                workbook.Save("Pivot_HiddenColumn.xlsx");

                // 5. Show the previously hidden column field by adding it now
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");

                // Refresh cache and calculate after making the field visible
                pivot.RefreshData();
                pivot.CalculateData();

                // Save the final workbook where the column field is visible
                workbook.Save("Pivot_ColumnShown.xlsx");

                Console.WriteLine("Pivot table created. Hidden column saved to 'Pivot_HiddenColumn.xlsx'.");
                Console.WriteLine("Column field made visible and saved to 'Pivot_ColumnShown.xlsx'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error: " + ex.Message);
            }
        }
    }
}