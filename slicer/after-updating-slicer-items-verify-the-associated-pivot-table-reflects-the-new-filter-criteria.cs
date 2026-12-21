// Title: Programmatically update slicer selections and confirm the pivot table reflects the filter using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# how to change slicer selected items and refresh linked pivot table | C# code to filter a pivot table via slicer selection with Aspose.Cells | verify pivot table rows after modifying slicer cache items in Aspose.Cells .NET | refresh all pivots after slicer update using Aspose.Cells workbook.RefreshAll | select specific slicer items programmatically in Aspose.Cells C# example
// Tags: Aspose.Cells slicer cache item selection C# | Aspose.Cells refresh linked pivot table .NET | Aspose.Cells verify pivot items after slicer filter | Aspose.Cells workbook.RefreshAll pivot update | Aspose.Cells programmatic slicer manipulation

using System;
using System.Linq;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Slicers;

namespace SlicerPivotVerification
{
    // The example creates a workbook with sample data, adds a pivot table, inserts a slicer linked to the "Category" field, programmatically selects only "Apple" and "Banana" in the slicer, calls workbook.RefreshAll to update the pivot table, prints the pivot row items before and after the slicer change, and saves the workbook as SlicerPivotVerification.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and fill it with sample data
                Workbook workbook = new Workbook();
                Worksheet dataSheet = workbook.Worksheets[0];
                dataSheet.Name = "Data";

                // Header row
                dataSheet.Cells["A1"].PutValue("Category");
                dataSheet.Cells["B1"].PutValue("Year");
                dataSheet.Cells["C1"].PutValue("Amount");

                // Sample rows
                string[] categories = { "Apple", "Banana", "Cherry", "Apple", "Banana", "Cherry", "Apple", "Banana", "Cherry" };
                int[] years = { 2020, 2020, 2020, 2021, 2021, 2021, 2022, 2022, 2022 };
                int[] amounts = { 50, 60, 70, 80, 90, 100, 110, 120, 130 };

                for (int i = 0; i < categories.Length; i++)
                {
                    dataSheet.Cells[i + 1, 0].PutValue(categories[i]); // Column A
                    dataSheet.Cells[i + 1, 1].PutValue(years[i]);    // Column B
                    dataSheet.Cells[i + 1, 2].PutValue(amounts[i]); // Column C
                }

                // 2. Add a pivot table based on the data range
                Worksheet pivotSheet = workbook.Worksheets.Add("Pivot");
                PivotTableCollection pivots = pivotSheet.PivotTables;
                int pivotIdx = pivots.Add("=Data!A1:C9", "A3", "SalesPivot");
                PivotTable pivot = pivots[pivotIdx];

                // Configure pivot: Category as rows, Year as columns, Amount as data
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;
                pivot.RefreshData();
                pivot.CalculateData();

                // 3. Add a slicer linked to the pivot table for the "Category" field
                int slicerIdx = pivotSheet.Slicers.Add(pivot, "Category", "E3");
                Slicer slicer = pivotSheet.Slicers[slicerIdx];

                // Display initial state
                Console.WriteLine("=== Initial Pivot Row Items (All Categories) ===");
                PrintPivotRowItems(pivot);

                // 4. Update slicer items: select only "Apple" and "Banana", deselect others
                SlicerCacheItemCollection cacheItems = slicer.SlicerCache.SlicerCacheItems;
                foreach (SlicerCacheItem item in cacheItems)
                {
                    // The Value property holds the category name
                    string val = item.Value?.ToString() ?? string.Empty;
                    if (val == "Apple" || val == "Banana")
                        item.Selected = true;
                    else
                        item.Selected = false;
                }

                // 5. Refresh the pivot table so it reflects the new slicer filter
                // RefreshAll will refresh all pivot tables and slicers in the workbook
                workbook.RefreshAll();

                // 6. Verify that the pivot table now contains only the selected categories
                Console.WriteLine("\n=== Pivot Row Items After Slicer Update (Apple & Banana) ===");
                PrintPivotRowItems(pivot);

                // Optional: Save the workbook to inspect manually
                string outPath = "SlicerPivotVerification.xlsx";
                workbook.Save(outPath);
                Console.WriteLine($"\nWorkbook saved to: {outPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="pivot">The pivot table to inspect.</param>
        private static void PrintPivotRowItems(PivotTable pivot)
        {
            // RowFields[0] corresponds to the "Category" field we added
            if (pivot.RowFields.Count == 0)
            {
                Console.WriteLine("No row fields defined.");
                return;
            }

            PivotField rowField = pivot.RowFields[0];
            if (rowField.PivotItems == null || rowField.PivotItems.Count == 0)
            {
                Console.WriteLine("No pivot items found for the row field.");
                return;
            }

            foreach (PivotItem item in rowField.PivotItems)
            {
                // Only items that are visible after filtering are returned
                Console.WriteLine($"- {item.Value}");
            }
        }
    }
}
