// Title: How to refresh nested child pivot tables from a parent pivot table using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# refresh child pivot tables after updating source data | Programmatically refresh dependent pivot tables with Aspose.Cells .NET | C# synchronize parent and nested pivot tables in Excel using Aspose.Cells | Recalculate multiple pivot tables after data change with Aspose.Cells | Refresh pivot cache for nested pivot tables in an Aspose.Cells workbook
// Tags: Aspose.Cells refresh pivot cache .NET | nested pivot table synchronization C# | programmatic refresh of dependent pivot tables | Excel pivot table hierarchy update Aspose | PivotTable.CalculateData example

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace RefreshNestedPivotTables
{
    // The example creates an Excel workbook, adds a parent pivot table (Category vs Year) and a child pivot table (SubCategory vs Year) using Aspose.Cells, modifies a sales value, refreshes the parent pivot cache and recalculates its data, then manually refreshes the child pivot cache to keep the hierarchy synchronized, and finally saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to output file
                const string outputPath = "NestedPivotRefreshDemo.xlsx";

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // ------------------------------------------------------------
                // 1. Populate sample data that will be used by the pivot tables
                // ------------------------------------------------------------
                // Header row
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("SubCategory");
                cells["C1"].PutValue("Year");
                cells["D1"].PutValue("Sales");

                // Sample rows
                string[,] data = new string[,]
                {
                    { "Food", "Fruit", "2020", "1200" },
                    { "Food", "Vegetable", "2020", "800" },
                    { "Food", "Fruit", "2021", "1500" },
                    { "Food", "Vegetable", "2021", "950" },
                    { "Beverage", "Tea", "2020", "500" },
                    { "Beverage", "Coffee", "2020", "700" },
                    { "Beverage", "Tea", "2021", "650" },
                    { "Beverage", "Coffee", "2021", "850" }
                };

                for (int i = 0; i < data.GetLength(0); i++)
                {
                    cells[i + 2, 0].PutValue(data[i, 0]); // Category
                    cells[i + 2, 1].PutValue(data[i, 1]); // SubCategory
                    cells[i + 2, 2].PutValue(data[i, 2]); // Year
                    cells[i + 2, 3].PutValue(Convert.ToDouble(data[i, 3])); // Sales
                }

                // ------------------------------------------------------------
                // 2. Create the parent pivot table (using non‑obsolete overload)
                // ------------------------------------------------------------
                string sourceRange = "A1:D9";
                // Destination cell F3 -> row index 2, column index 5 (zero‑based)
                PivotTableCreateOptions parentOptions = new PivotTableCreateOptions { IsXlsClassic = true };
                PivotTable parentPivot = sheet.PivotTables.Add(sourceRange, 2, 5, parentOptions);

                // Configure parent pivot: Category as row, Year as column, Sales as data
                parentPivot.AddFieldToArea(PivotFieldType.Row, "Category");
                parentPivot.AddFieldToArea(PivotFieldType.Column, "Year");
                parentPivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // ------------------------------------------------------------
                // 3. Create a child pivot table (independent source for demo)
                // ------------------------------------------------------------
                // Destination cell F20 -> row index 19, column index 5
                PivotTableCreateOptions childOptions = new PivotTableCreateOptions { IsXlsClassic = true };
                PivotTable childPivot = sheet.PivotTables.Add(sourceRange, 19, 5, childOptions);

                // Configure child pivot: SubCategory as row, Year as column, Sales as data
                childPivot.AddFieldToArea(PivotFieldType.Row, "SubCategory");
                childPivot.AddFieldToArea(PivotFieldType.Column, "Year");
                childPivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // ------------------------------------------------------------
                // 4. Initial calculation of both pivot tables
                // ------------------------------------------------------------
                parentPivot.PivotCache.Refresh();
                parentPivot.CalculateData();

                childPivot.PivotCache.Refresh();
                childPivot.CalculateData();

                // ------------------------------------------------------------
                // 5. Simulate a data change that should be reflected in both pivots
                // ------------------------------------------------------------
                // Increase sales for "Food" -> "Fruit" in 2021 (row 5 corresponds to Fruit 2021)
                cells["D5"].PutValue(2000);

                // ------------------------------------------------------------
                // 6. Refresh parent and its dependent (child) pivot tables
                // ------------------------------------------------------------
                parentPivot.PivotCache.Refresh();
                parentPivot.CalculateData();

                // Child pivot is independent; refresh it manually
                childPivot.PivotCache.Refresh();
                childPivot.CalculateData();

                // ------------------------------------------------------------
                // 7. Save the workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
                Console.WriteLine("Parent and child pivot tables have been refreshed and synchronized.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
