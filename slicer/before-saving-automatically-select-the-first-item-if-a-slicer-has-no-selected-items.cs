// Title: How to programmatically select the first slicer item when no selection exists before saving an Excel workbook with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# select first slicer item if none selected before workbook save | ensure slicer has a default selection using Aspose.Cells .NET API | C# code to check slicer selections and set default in Excel file | Aspose.Cells programmatically set slicer default value in pivot table | auto-select slicer item in generated XLSX with Aspose.Cells
// Tags: Aspose.Cells slicer default selection | C# set slicer cache item selected | programmatic slicer item selection Aspose.Cells | Excel workbook slicer auto-select .NET | pivot table slicer handling Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Slicers;

namespace SlicerAutoSelectDemo
{
    // The example creates a workbook, adds sample data, a pivot table, and a slicer for the Fruit field, then iterates through all slicers to detect if any items are selected. If a slicer has no selection and contains items, the code selects the first item before saving the workbook as an XLSX file using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet dataSheet = workbook.Worksheets[0];
                dataSheet.Name = "Data";

                // Populate sample data for the pivot table
                Cells cells = dataSheet.Cells;
                cells["A1"].PutValue("Fruit");
                cells["B1"].PutValue("Year");
                cells["C1"].PutValue("Amount");

                string[] fruits = { "Apple", "Banana", "Cherry", "Apple", "Banana", "Cherry", "Apple", "Banana", "Cherry" };
                int[] years =   { 2020,   2020,   2020,   2021,   2021,   2021,   2022,   2022,   2022 };
                int[] amounts = { 50,    70,    90,    55,    75,    95,    60,    80,    100 };

                for (int i = 0; i < fruits.Length; i++)
                {
                    cells[i + 1, 0].PutValue(fruits[i]);   // Column A
                    cells[i + 1, 1].PutValue(years[i]);   // Column B
                    cells[i + 1, 2].PutValue(amounts[i]); // Column C
                }

                // Add a pivot table based on the data range
                Worksheet pivotSheet = workbook.Worksheets.Add("Pivot");
                PivotTableCollection pivots = pivotSheet.PivotTables;
                int pivotIndex = pivots.Add("=Data!A1:C9", "A3", "FruitPivot");
                PivotTable pivot = pivots[pivotIndex];
                pivot.AddFieldToArea(PivotFieldType.Row, "Fruit");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;
                pivot.RefreshData();
                pivot.CalculateData();

                // Add a slicer for the "Fruit" field
                int slicerIndex = pivotSheet.Slicers.Add(pivot, "Fruit", "FruitSlicer");
                Slicer slicer = pivotSheet.Slicers[slicerIndex];

                // OPTIONAL: Clear any existing selections to simulate the "no selection" case
                // (In a fresh workbook the slicer has no selections by default)
                // Ensure that at least one item is selected before saving
                EnsureSlicerHasSelection(workbook);

                // Save the workbook
                string outputPath = "SlicerAutoSelectDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="workbook">The workbook to process.</param>
        private static void EnsureSlicerHasSelection(Workbook workbook)
        {
            foreach (Worksheet ws in workbook.Worksheets)
            {
                // The Slicers property returns the collection of slicers placed on the worksheet
                foreach (Slicer slicer in ws.Slicers)
                {
                    SlicerCacheItemCollection cacheItems = slicer.SlicerCache.SlicerCacheItems;
                    bool anySelected = false;

                    // Determine whether any item is currently selected
                    foreach (SlicerCacheItem item in cacheItems)
                    {
                        if (item.Selected)
                        {
                            anySelected = true;
                            break;
                        }
                    }

                    // If none are selected and the slicer contains at least one item, select the first one
                    if (!anySelected && cacheItems.Count > 0)
                    {
                        cacheItems[0].Selected = true;
                        Console.WriteLine($"Slicer '{slicer.Name}' had no selection. First item '{cacheItems[0].Value}' was selected.");
                    }
                }
            }
        }
    }
}
