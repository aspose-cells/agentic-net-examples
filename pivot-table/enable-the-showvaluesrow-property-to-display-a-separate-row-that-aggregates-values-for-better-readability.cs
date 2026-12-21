// Title: How to enable the ShowValuesRow property on an Aspose.Cells PivotTable to display an aggregated values row in C#
// Common Searches: Aspose.Cells C# set ShowValuesRow to true for a pivot table | display a separate values row in an Excel pivot using Aspose.Cells | enable aggregated values row in Aspose.Cells pivot table example | C# code to show values row in an Aspose.Cells pivot table | use RefreshData and CalculateData after turning on ShowValuesRow in Aspose.Cells | save a pivot table with a values row as XLSX using Aspose.Cells
// Tags: Aspose.Cells ShowValuesRow property C# | pivot table aggregated values row Aspose.Cells | enable values row in Excel pivot Aspose.Cells | RefreshData CalculateData methods Aspose.Cells | save pivot table as XLSX Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace ShowValuesRowDemo
{
    // The example creates a workbook, fills it with sample data, adds a pivot table, enables the ShowValuesRow property to display a separate aggregated values row, refreshes and calculates the pivot data, and saves the result as an XLSX file using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook.
                Workbook workbook = new Workbook();

                // Access the first worksheet.
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the pivot table.
                Cells cells = sheet.Cells;
                cells["A1"].PutValue("Fruit");
                cells["B1"].PutValue("Quantity");
                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(10);
                cells["A3"].PutValue("Orange");
                cells["B3"].PutValue(15);
                cells["A4"].PutValue("Banana");
                cells["B4"].PutValue(20);
                cells["A5"].PutValue("Apple");
                cells["B5"].PutValue(5);
                cells["A6"].PutValue("Orange");
                cells["B6"].PutValue(7);

                // Add a pivot table based on the data range A1:B6.
                // The pivot table will be placed with its top‑left corner at cell C3.
                int pivotIndex = sheet.PivotTables.Add("A1:B6", "C3", "FruitPivot");
                PivotTable pivotTable = sheet.PivotTables[pivotIndex];

                // Configure the pivot table:
                // - Add "Fruit" as a row field.
                // - Add "Quantity" as a data field.
                pivotTable.AddFieldToArea(PivotFieldType.Row, 0);   // Column index 0 -> Fruit
                int dataFieldIndex = pivotTable.AddFieldToArea(PivotFieldType.Data, 1); // Column index 1 -> Quantity

                // Optionally, set the aggregation function for the data field (default is Sum).
                PivotField dataField = pivotTable.DataFields[dataFieldIndex];
                dataField.Function = ConsolidationFunction.Sum;

                // Display the initial state of ShowValuesRow.
                Console.WriteLine($"Initial ShowValuesRow: {pivotTable.ShowValuesRow}");

                // Enable the values row to aggregate values in a separate row.
                pivotTable.ShowValuesRow = true;

                // Verify that the property was set.
                Console.WriteLine($"ShowValuesRow after setting to true: {pivotTable.ShowValuesRow}");

                // Refresh and calculate the pivot table to reflect changes.
                pivotTable.RefreshData();
                pivotTable.CalculateData();

                // Save the workbook to a file in the executable's directory.
                string outputPath = "PivotTableShowValuesRowDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
