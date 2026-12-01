// Title: Enable ShowValuesRow to add an aggregated values row in an Aspose.Cells PivotTable using C#
// Common Searches: Aspose.Cells C# enable values row in pivot table | Add an aggregated row to Excel pivot using Aspose.Cells API | How to refresh and calculate pivot after modifying layout in Aspose.Cells | Create a pivot table and save as XLSX with Aspose.Cells C# example | Display total values row in Excel pivot programmatically with Aspose.Cells
// Tags: Aspose.Cells PivotTable ShowValuesRow | C# enable values row in Excel pivot | Aspose.Cells refresh calculate pivot data | Create pivot table with aggregated row C# | Save workbook as XLSX using Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace ShowValuesRowDemo
{
    // The example creates a workbook, fills it with sample data, adds a PivotTable, configures row, column, and data fields, enables the ShowValuesRow property to insert an extra aggregated values row, refreshes and calculates the pivot, and saves the result as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the pivot table
                Cells cells = sheet.Cells;
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Item");
                cells["C1"].PutValue("Quantity");

                cells["A2"].PutValue("Fruit");
                cells["B2"].PutValue("Apple");
                cells["C2"].PutValue(10);

                cells["A3"].PutValue("Fruit");
                cells["B3"].PutValue("Orange");
                cells["C3"].PutValue(15);

                cells["A4"].PutValue("Vegetable");
                cells["B4"].PutValue("Carrot");
                cells["C4"].PutValue(20);

                cells["A5"].PutValue("Vegetable");
                cells["B5"].PutValue("Broccoli");
                cells["C5"].PutValue(12);

                // Define the source range for the pivot table
                string sourceRange = "A1:C5";

                // Add a pivot table to the worksheet at position D3
                int pivotIndex = sheet.PivotTables.Add(sourceRange, "D3", "DemoPivot");
                PivotTable pivotTable = sheet.PivotTables[pivotIndex];

                // Configure the pivot table:
                // - Category as row field
                // - Item as column field
                // - Quantity as data field
                pivotTable.AddFieldToArea(PivotFieldType.Row, 0);      // Column A (Category)
                pivotTable.AddFieldToArea(PivotFieldType.Column, 1);   // Column B (Item)
                int dataFieldIndex = pivotTable.AddFieldToArea(PivotFieldType.Data, 2); // Column C (Quantity)

                // Optionally set the aggregation function (Sum is default)
                PivotField dataField = pivotTable.DataFields[dataFieldIndex];
                dataField.Function = ConsolidationFunction.Sum;

                // Display the initial state of ShowValuesRow
                Console.WriteLine("Initial ShowValuesRow: " + pivotTable.ShowValuesRow);

                // Enable the ShowValuesRow property to add an extra row that aggregates values
                pivotTable.ShowValuesRow = true;

                // Verify that the property was set
                Console.WriteLine("After setting ShowValuesRow to true: " + pivotTable.ShowValuesRow);

                // Refresh and calculate the pivot table to apply changes
                pivotTable.RefreshData();
                pivotTable.CalculateData();

                // Save the workbook to a file
                string outputPath = "PivotTable_ShowValuesRow_Demo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine("Workbook saved successfully to: " + outputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine("Stack Trace: " + ex.StackTrace);
            }
        }
    }
}
