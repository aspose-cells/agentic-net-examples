// Title: Compare slicer selection states before and after calling Refresh with Aspose.Cells in C#
// Common Searches: Aspose.Cells C# compare slicer selected items before and after Refresh | How to read SlicerCacheItem.Selected values and detect changes after Refresh in Aspose.Cells | C# example to verify slicer selection updates when refreshing a pivot table with Aspose.Cells | Retrieve slicer selection state, modify items, and log differences after Refresh using Aspose.Cells | Detect changes in slicer item selection after calling Refresh on a pivot table slicer in C#
// Tags: Aspose.Cells slicer selection state tracking | C# refresh slicer linked to pivot table | Aspose.Cells SlicerCacheItem Selected property | detect slicer selection changes Aspose.Cells | pivot table slicer comparison C#

using System;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Slicers;

namespace SlicerSelectionComparison
{
    // The example creates a workbook with sample data, builds a pivot table, adds a slicer for the "Fruit" field, captures the Selected flags of all slicer items, programmatically selects only the first item, calls slicer.Refresh() to apply the change, captures the Selected flags again, compares the before and after collections, reports any differences, and saves the workbook for visual verification.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook with sample data, a pivot table and a slicer
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Sample data
                // Header
                cells["A1"].PutValue("Fruit");
                cells["B1"].PutValue("Year");
                cells["C1"].PutValue("Amount");

                // Data rows
                string[] fruits = { "Apple", "Banana", "Cherry", "Apple", "Banana", "Cherry", "Apple", "Banana", "Cherry" };
                int[] years = { 2020, 2020, 2020, 2021, 2021, 2021, 2022, 2022, 2022 };
                int[] amounts = { 50, 60, 70, 80, 90, 100, 110, 120, 130 };

                for (int i = 0; i < fruits.Length; i++)
                {
                    cells[i + 1, 0].PutValue(fruits[i]);   // Column A
                    cells[i + 1, 1].PutValue(years[i]);   // Column B
                    cells[i + 1, 2].PutValue(amounts[i]); // Column C
                }

                // Create a pivot table based on the data range
                PivotTableCollection pivots = sheet.PivotTables;
                int pivotIdx = pivots.Add("=Sheet1!A1:C9", "E12", "FruitPivot");
                PivotTable pivot = pivots[pivotIdx];
                pivot.AddFieldToArea(PivotFieldType.Row, "Fruit");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");
                pivot.RefreshData();
                pivot.CalculateData();

                // Add a slicer linked to the pivot table for the "Fruit" field
                int slicerIdx = sheet.Slicers.Add(pivot, "Fruit", "G2");
                Slicer slicer = sheet.Slicers[slicerIdx];

                // -----------------------------------------------------------------
                // 2. Capture selection states BEFORE any manual changes
                // -----------------------------------------------------------------
                List<bool> beforeStates = GetSelectionStates(slicer);
                Console.WriteLine("Selection states BEFORE manual change:");
                PrintSelectionStates(slicer, beforeStates);

                // -----------------------------------------------------------------
                // 3. Change selection: select only the first item, deselect the rest
                // -----------------------------------------------------------------
                SlicerCacheItemCollection items = slicer.SlicerCache.SlicerCacheItems;
                for (int i = 0; i < items.Count; i++)
                {
                    items[i].Selected = (i == 0); // only first item selected
                }

                // Refresh the slicer so that the pivot table reflects the new selection
                // Slicer has a Refresh method in the API; if not, Workbook.RefreshAll() works as well.
                slicer.Refresh();

                // -----------------------------------------------------------------
                // 4. Capture selection states AFTER the Refresh call
                // -----------------------------------------------------------------
                List<bool> afterStates = GetSelectionStates(slicer);
                Console.WriteLine("\nSelection states AFTER Refresh:");
                PrintSelectionStates(slicer, afterStates);

                // -----------------------------------------------------------------
                // 5. Compare the two state collections and report differences
                // -----------------------------------------------------------------
                bool anyDifference = false;
                for (int i = 0; i < beforeStates.Count && i < afterStates.Count; i++)
                {
                    if (beforeStates[i] != afterStates[i])
                    {
                        anyDifference = true;
                        Console.WriteLine($"Item \"{items[i].Value}\" changed from {beforeStates[i]} to {afterStates[i]}");
                    }
                }

                if (!anyDifference)
                {
                    Console.WriteLine("\nNo differences detected between before and after states.");
                }

                // Save the workbook for visual verification (optional)
                string outputPath = "SlicerSelectionComparison.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"\nWorkbook saved to \"{outputPath}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static List<bool> GetSelectionStates(Slicer slicer)
        {
            List<bool> states = new List<bool>();
            SlicerCacheItemCollection items = slicer.SlicerCache.SlicerCacheItems;
            foreach (SlicerCacheItem item in items)
            {
                states.Add(item.Selected);
            }
            return states;
        }

        /// <summary>
        /// Prints the selection state of each slicer item to the console.
        /// </summary>
        private static void PrintSelectionStates(Slicer slicer, List<bool> states)
        {
            SlicerCacheItemCollection items = slicer.SlicerCache.SlicerCacheItems;
            for (int i = 0; i < items.Count && i < states.Count; i++)
            {
                Console.WriteLine($"Item \"{items[i].Value}\": Selected = {states[i]}");
            }
        }
    }
}
