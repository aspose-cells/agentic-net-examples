using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace RefreshAllPivotTables
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a sample workbook with data and a pivot table.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate sample data (A1:C9)
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Year");
                cells["C1"].PutValue("Sales");

                string[] products = { "Apple", "Banana", "Cherry", "Apple", "Banana", "Cherry", "Apple", "Banana", "Cherry" };
                int[] years = { 2020, 2020, 2020, 2021, 2021, 2021, 2022, 2022, 2022 };
                int[] sales = { 120, 150, 130, 140, 160, 150, 130, 170, 160 };

                for (int i = 0; i < products.Length; i++)
                {
                    cells[i + 1, 0].PutValue(products[i]); // Column A
                    cells[i + 1, 1].PutValue(years[i]);   // Column B
                    cells[i + 1, 2].PutValue(sales[i]);   // Column C
                }

                // Add a pivot table based on the data range A1:C9
                PivotTableCollection pivots = sheet.PivotTables;
                int pivotIndex = pivots.Add("=Sheet1!A1:C9", "E3", "SalesPivot");
                PivotTable pivot = pivots[pivotIndex];

                // Configure pivot fields
                pivot.AddFieldToArea(PivotFieldType.Row, "Product");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Save the initial workbook (optional)
                workbook.Save("sample.xlsx", SaveFormat.Xlsx);
                Console.WriteLine("Initial workbook 'sample.xlsx' created.");

                // -----------------------------------------------------------------
                // 2. Simulate an update to the underlying data source.
                // -----------------------------------------------------------------
                // Change some sales values
                cells["C2"].PutValue(200); // Apple 2020
                cells["C5"].PutValue(210); // Banana 2021
                cells["C9"].PutValue(190); // Cherry 2022

                // -----------------------------------------------------------------
                // 3. Refresh all pivot tables in the workbook.
                // -----------------------------------------------------------------
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    foreach (PivotTable pt in ws.PivotTables)
                    {
                        // Use PivotTableCalculateOption to refresh data source before calculation
                        PivotTableCalculateOption calcOption = new PivotTableCalculateOption
                        {
                            RefreshData = true   // Refreshes the pivot cache from the updated data source
                        };

                        // Recalculate the pivot table with the option
                        pt.CalculateData(calcOption);
                    }
                }

                // -----------------------------------------------------------------
                // 4. Save the workbook after refreshing pivot tables.
                // -----------------------------------------------------------------
                workbook.Save("sample_refreshed.xlsx", SaveFormat.Xlsx);
                Console.WriteLine("Workbook with refreshed pivot tables saved as 'sample_refreshed.xlsx'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}