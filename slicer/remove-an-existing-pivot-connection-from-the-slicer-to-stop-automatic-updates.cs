// Title: Detach a slicer from its pivot table in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# remove slicer connection from pivot table | C# code to unlink slicer from pivot table using Aspose.Cells | How to stop a slicer from automatically updating a pivot table with Aspose.Cells | RemovePivotConnection method example in Aspose.Cells .NET | Aspose.Cells detach slicer from pivot table example
// Tags: Aspose.Cells RemovePivotConnection API | C# slicer pivot unlink Aspose.Cells | Excel workbook slicer disconnection Aspose.Cells | Aspose.Cells pivot table slicer example | C# remove slicer connection Excel file

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Slicers;

namespace RemoveSlicerPivotConnectionDemo
{
    // The sample creates a workbook, adds fruit data, builds a pivot table, attaches a slicer to the pivot, then uses the RemovePivotConnection method to detach the slicer so it no longer updates the pivot automatically. It demonstrates the disconnection, modifies source data, refreshes the pivot, and saves the workbook as an .xlsx file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet dataSheet = workbook.Worksheets[0];
                dataSheet.Name = "Data";

                // 2. Populate sample data for the pivot table.
                // Header row
                dataSheet.Cells["A1"].PutValue("Fruit");
                dataSheet.Cells["B1"].PutValue("Quantity");

                // Data rows
                dataSheet.Cells["A2"].PutValue("Apple");
                dataSheet.Cells["B2"].PutValue(10);
                dataSheet.Cells["A3"].PutValue("Orange");
                dataSheet.Cells["B3"].PutValue(15);
                dataSheet.Cells["A4"].PutValue("Banana");
                dataSheet.Cells["B4"].PutValue(20);
                dataSheet.Cells["A5"].PutValue("Apple");
                dataSheet.Cells["B5"].PutValue(5);
                dataSheet.Cells["A6"].PutValue("Orange");
                dataSheet.Cells["B6"].PutValue(8);

                // 3. Add a new worksheet that will host the pivot table.
                Worksheet pivotSheet = workbook.Worksheets.Add("Pivot");
                
                // 4. Create a pivot table based on the data range.
                // The source range is the whole data area (including headers).
                string sourceRange = "=Data!A1:B6";
                PivotTableCollection pivotTables = pivotSheet.PivotTables;
                int pivotIndex = pivotTables.Add(sourceRange, "A3", "FruitPivot");
                PivotTable pivotTable = pivotTables[pivotIndex];

                // 5. Configure the pivot table: Fruit as row field, Quantity as data field.
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Fruit");
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Quantity");
                pivotTable.RefreshData();
                pivotTable.CalculateData();

                // 6. Add a slicer that is initially connected to the pivot table.
                // The slicer will filter the "Fruit" field.
                int slicerIndex = pivotSheet.Slicers.Add(pivotTable, "Fruit", "FruitSlicer");
                Slicer slicer = pivotSheet.Slicers[slicerIndex];

                Console.WriteLine("Slicer added and connected to the pivot table.");

                // 7. Remove the pivot connection from the slicer.
                // After this call the slicer will no longer affect the pivot table automatically.
                slicer.RemovePivotConnection(pivotTable);
                Console.WriteLine("Pivot connection removed from the slicer.");

                // 8. (Optional) Demonstrate that the slicer is still present but not linked.
                // Change some source data, refresh the pivot, and observe that the slicer state does not change.
                dataSheet.Cells["B2"].PutValue(999); // Change Apple quantity
                pivotTable.RefreshData();
                pivotTable.CalculateData();
                Console.WriteLine("Data changed and pivot refreshed; slicer remains disconnected.");

                // 9. Save the workbook to a file.
                string outputPath = "RemoveSlicerPivotConnectionDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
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
