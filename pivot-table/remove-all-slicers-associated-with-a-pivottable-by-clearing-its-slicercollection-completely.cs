// Title: Remove all slicers from a PivotTable by clearing the worksheet's SlicerCollection in C# with Aspose.Cells
// Common Searches: C# Aspose.Cells how to clear slicers linked to a pivot table | remove every slicer from a worksheet using Aspose.Cells API | Aspose.Cells clear slicer collection for pivot table in .NET | delete all slicers associated with a PivotTable programmatically | Aspose.Cells C# remove slicer after adding to pivot sheet
// Tags: Aspose.Cells slicer collection clear method | C# delete pivot slicers Aspose | Worksheet slicer removal Aspose.Cells | PivotTable slicer unlink Aspose.Cells | Aspose.Cells workbook without slicers

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Slicers;

namespace RemovePivotSlicersDemo
{
    // The example creates a workbook, adds sample data, builds a PivotTable, inserts a slicer linked to the PivotTable, then obtains the worksheet's SlicerCollection and calls Clear() to delete all slicers—including those attached to the PivotTable—before saving the file as PivotWithoutSlicers.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook and populate it with sample data
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet dataSheet = workbook.Worksheets[0];
                dataSheet.Name = "Data";

                // Header row
                dataSheet.Cells["A1"].PutValue("Fruit");
                dataSheet.Cells["B1"].PutValue("Year");
                dataSheet.Cells["C1"].PutValue("Amount");

                // Sample rows
                string[] fruits = { "Apple", "Banana", "Apple", "Banana", "Apple", "Banana" };
                int[] years = { 2020, 2020, 2021, 2021, 2022, 2022 };
                int[] amounts = { 50, 70, 60, 80, 55, 85 };

                for (int i = 0; i < fruits.Length; i++)
                {
                    dataSheet.Cells[i + 1, 0].PutValue(fruits[i]);   // Column A
                    dataSheet.Cells[i + 1, 1].PutValue(years[i]);   // Column B
                    dataSheet.Cells[i + 1, 2].PutValue(amounts[i]); // Column C
                }

                // -----------------------------------------------------------------
                // 2. Add a PivotTable based on the data range
                // -----------------------------------------------------------------
                Worksheet pivotSheet = workbook.Worksheets.Add("Pivot");
                PivotTableCollection pivots = pivotSheet.PivotTables;
                int pivotIndex = pivots.Add("=Data!A1:C7", "A3", "FruitPivot");
                PivotTable pivot = pivots[pivotIndex];

                // Configure the PivotTable fields
                pivot.AddFieldToArea(PivotFieldType.Row, "Fruit");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;
                pivot.RefreshData();
                pivot.CalculateData();

                // -----------------------------------------------------------------
                // 3. Add a slicer that is linked to the PivotTable
                // -----------------------------------------------------------------
                // The slicer will filter the "Fruit" field.
                // Adding the slicer at cell E3 (top‑left corner of the slicer)
                int slicerIndex = pivotSheet.Slicers.Add(pivot, "E3", "Fruit");
                Slicer slicer = pivotSheet.Slicers[slicerIndex];
                slicer.Caption = "Fruit Slicer";
                slicer.StyleType = SlicerStyleType.SlicerStyleLight1;

                Console.WriteLine($"Added slicer '{slicer.Caption}' linked to PivotTable '{pivot.Name}'.");

                // -----------------------------------------------------------------
                // 4. Remove **all** slicers associated with the PivotTable
                // -----------------------------------------------------------------
                // The SlicerCollection belongs to the worksheet, not the PivotTable.
                // Calling Clear() removes every slicer on that worksheet, which also
                // removes the connection between the slicer and the PivotTable.
                SlicerCollection slicerCollection = pivotSheet.Slicers;
                int slicerCountBefore = slicerCollection.Count;
                slicerCollection.Clear();
                Console.WriteLine($"Slicer collection cleared. Count before: {slicerCountBefore}, after: {slicerCollection.Count}");

                // -----------------------------------------------------------------
                // 5. Save the workbook to verify the result
                // -----------------------------------------------------------------
                string outFile = "PivotWithoutSlicers.xlsx";
                workbook.Save(outFile);
                Console.WriteLine($"Workbook saved to '{outFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
