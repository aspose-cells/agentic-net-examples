using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace HidePivotFieldDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and populate it with sample data
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header row
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Region");
                cells["C1"].PutValue("Sales");

                // Sample data (10 rows)
                string[] categories = { "Electronics", "Electronics", "Furniture", "Furniture", "Office Supplies",
                                        "Office Supplies", "Electronics", "Furniture", "Office Supplies", "Electronics" };
                string[] regions = { "North", "South", "East", "West", "North",
                                     "South", "East", "West", "North", "South" };
                double[] sales = { 1200, 850, 430, 670, 210, 340, 1500, 780, 190, 950 };

                for (int i = 0; i < categories.Length; i++)
                {
                    cells[i + 1, 0].PutValue(categories[i]); // Column A
                    cells[i + 1, 1].PutValue(regions[i]);   // Column B
                    cells[i + 1, 2].PutValue(sales[i]);     // Column C
                }

                // -----------------------------------------------------------------
                // 2. Add a PivotTable based on the data range
                // -----------------------------------------------------------------
                // Data range: A1:C11 (including header)
                string sourceData = "=Sheet1!A1:C11";
                // Destination top‑left cell for the PivotTable
                string destination = "E3";

                PivotTableCollection pivotTables = sheet.PivotTables;
                int pivotIndex = pivotTables.Add(sourceData, destination, "SalesPivot");
                PivotTable pivot = pivotTables[pivotIndex];

                // Add fields to the PivotTable
                // Row field: Category
                // Column field: Region
                // Data field: Sales (sum)
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Column, "Region");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Optional: give the PivotTable a style
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // -----------------------------------------------------------------
                // 3. Hide a specific PivotField from the report area
                // -----------------------------------------------------------------
                // Example: hide the "Region" field (currently in the column area)
                PivotField regionField = null;

                // First, try to locate it in the ColumnFields collection
                foreach (PivotField pf in pivot.ColumnFields)
                {
                    if (string.Equals(pf.Name, "Region", StringComparison.OrdinalIgnoreCase))
                    {
                        regionField = pf;
                        break;
                    }
                }

                // If not found there, fall back to BaseFields (the source fields)
                if (regionField == null)
                {
                    foreach (PivotField pf in pivot.BaseFields)
                    {
                        if (string.Equals(pf.Name, "Region", StringComparison.OrdinalIgnoreCase))
                        {
                            regionField = pf;
                            break;
                        }
                    }
                }

                if (regionField != null)
                {
                    // Remove the field from the column area to hide it from the view.
                    // This keeps the field in the cache but it will not be displayed.
                    if (pivot.ColumnFields.Contains(regionField))
                    {
                        pivot.ColumnFields.Remove(regionField);
                        Console.WriteLine($"PivotField \"{regionField.Name}\" has been hidden by removing it from the column area.");
                    }
                    else
                    {
                        Console.WriteLine($"PivotField \"{regionField.Name}\" is not in the column area; no removal needed.");
                    }
                }
                else
                {
                    Console.WriteLine("The specified PivotField \"Region\" could not be located.");
                }

                // -----------------------------------------------------------------
                // 4. Refresh and calculate the PivotTable to apply changes
                // -----------------------------------------------------------------
                // Refresh the underlying cache (preferred over the obsolete RefreshData)
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // -----------------------------------------------------------------
                // 5. Save the workbook
                // -----------------------------------------------------------------
                string outFile = "HidePivotFieldDemo.xlsx";
                workbook.Save(outFile);
                Console.WriteLine($"Workbook saved successfully to \"{outFile}\".");
            }
            catch (Exception ex)
            {
                // Any unexpected errors are written to the console.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}