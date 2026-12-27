using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Slicers;

namespace SlicerShowZeroItemsDemo
{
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

                // ------------------------------------------------------------
                // 1. Populate sample data that will be used for the pivot table
                // ------------------------------------------------------------
                // Header row
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Year");
                cells["C1"].PutValue("Amount");

                // Data rows (some combinations will have no data)
                string[] categories = { "Fruit", "Fruit", "Vegetable", "Vegetable", "Grain", "Grain" };
                int[] years = { 2020, 2021, 2020, 2021, 2020, 2021 };
                double[] amounts = { 120, 150, 80, 90, 60, 70 };

                for (int i = 0; i < categories.Length; i++)
                {
                    cells[i + 1, 0].PutValue(categories[i]);   // Column A
                    cells[i + 1, 1].PutValue(years[i]);       // Column B
                    cells[i + 1, 2].PutValue(amounts[i]);     // Column C
                }

                // ------------------------------------------------------------
                // 2. Create a pivot table based on the data range
                // ------------------------------------------------------------
                // Data range: A1:C7
                // Destination top‑left cell for the pivot table: E3 (row index 2, column index 4)
                PivotTableCreateOptions options = new PivotTableCreateOptions();
                PivotTable pivot = sheet.PivotTables.Add("A1:C7", 2, 4, options);

                // Add fields to the pivot table
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

                // Refresh the pivot cache and calculate data
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // ------------------------------------------------------------
                // 3. Add a slicer linked to the "Category" field of the pivot
                // ------------------------------------------------------------
                // The slicer will be placed at cell G3
                int slicerIndex = sheet.Slicers.Add(pivot, "Category", "G3");
                Slicer slicer = sheet.Slicers[slicerIndex];

                // ------------------------------------------------------------
                // 4. Configure the slicer to show items with no data
                // ------------------------------------------------------------
                slicer.ShowAllItems = true;
                slicer.ShowTypeOfItemsWithNoData = ItemsWithNoDataShowMode.Natural;

                // Optional: give the slicer a caption and a style for visual clarity
                slicer.Caption = "Category Filter (Show items with no data)";
                slicer.StyleType = SlicerStyleType.SlicerStyleLight2;

                // ------------------------------------------------------------
                // 5. Save the workbook
                // ------------------------------------------------------------
                string outputPath = "SlicerShowZeroItemsDemo.xlsx";

                // Save the workbook (directory creation not required for a file in the current folder)
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}