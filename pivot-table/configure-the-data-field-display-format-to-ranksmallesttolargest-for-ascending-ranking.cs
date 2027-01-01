// Title: Configure a pivot table data field to rank values from smallest to largest with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# rank pivot table values ascending using ShowValuesSetting | Set PivotField ranking to smallest-to-largest in a .NET workbook | How to apply RankSmallestToLargest to a pivot data field with Aspose.Cells | C# example for ranking pivot table data field in Excel using Aspose.Cells | Aspose.Cells pivot table ranking order configuration code sample
// Tags: Aspose.Cells pivot field ranking | C# set RankSmallestToLargest | Excel pivot table ascending rank Aspose | ShowValuesSetting calculation type | PivotTable data field ranking configuration

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotRankExample
{
    // The example creates a workbook, fills it with sample data, adds a pivot table, places Category and Item as row fields and Quantity as a data field, then configures the data field to rank values from smallest to largest by setting ShowValuesSetting.CalculationType to PivotFieldDataDisplayFormat.RankSmallestToLargest, refreshes and calculates the pivot, and finally saves the workbook as an XLSX file.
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

                // Populate sample data for the pivot table
                // Header row
                cells["A1"].Value = "Category";
                cells["B1"].Value = "Item";
                cells["C1"].Value = "Quantity";

                // Data rows
                cells["A2"].Value = "Fruit";
                cells["B2"].Value = "Apple";
                cells["C2"].Value = 10;

                cells["A3"].Value = "Fruit";
                cells["B3"].Value = "Orange";
                cells["C3"].Value = 20;

                cells["A4"].Value = "Fruit";
                cells["B4"].Value = "Banana";
                cells["C4"].Value = 15;

                cells["A5"].Value = "Fruit";
                cells["B5"].Value = "Apple";
                cells["C5"].Value = 5;

                cells["A6"].Value = "Vegetable";
                cells["B6"].Value = "Carrot";
                cells["C6"].Value = 12;

                cells["A7"].Value = "Vegetable";
                cells["B7"].Value = "Broccoli";
                cells["C7"].Value = 8;

                // Add a pivot table based on the data range A1:C7
                // Destination top‑left cell is D3
                int pivotIndex = sheet.PivotTables.Add("A1:C7", "D3", "PivotTable1");
                PivotTable pivotTable = sheet.PivotTables[pivotIndex];

                // Add fields to the pivot table
                // Row field: Category
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Category");
                // Row field: Item (optional, to see ranking per item)
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Item");
                // Data field: Quantity
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Quantity");

                // Access the first data field (Quantity)
                PivotField dataField = pivotTable.DataFields[0];

                // Configure the data field to display ranking from smallest to largest
                dataField.ShowValuesSetting.CalculationType = PivotFieldDataDisplayFormat.RankSmallestToLargest;

                // Refresh and calculate the pivot table so the ranking is applied
                pivotTable.RefreshData();
                pivotTable.CalculateData();

                // Save the workbook to a file
                string outputPath = "PivotRankSmallestToLargest.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Pivot table created and saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the pivot table:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
