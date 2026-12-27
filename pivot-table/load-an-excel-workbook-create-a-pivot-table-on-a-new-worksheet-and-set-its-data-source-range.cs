using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input and output Excel files.
            // Ensure that the input file exists at the specified location.
            string inputPath = "input.xlsx";
            string outputPath = "output_with_pivot.xlsx";

            try
            {
                // Load the existing workbook.
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook loaded from \"{inputPath}\".");

                // Add a new worksheet that will host the pivot table.
                int newSheetIndex = workbook.Worksheets.Add();
                Worksheet pivotSheet = workbook.Worksheets[newSheetIndex];
                pivotSheet.Name = "PivotSheet";
                Console.WriteLine($"New worksheet \"{pivotSheet.Name}\" added at index {newSheetIndex}.");

                // Define the data source range.
                // This example assumes that the source data is on the first worksheet (index 0)
                // and occupies the range A1:C9. Adjust the range as needed for your data.
                string dataSourceRange = "=Sheet1!A1:C9";

                // Define the top‑left cell where the pivot table will be placed.
                string pivotTableLocation = "A3";

                // Create the pivot table.
                PivotTableCollection pivotTables = pivotSheet.PivotTables;
                int pivotIndex = pivotTables.Add(dataSourceRange, pivotTableLocation, "MyPivotTable");
                PivotTable pivotTable = pivotTables[pivotIndex];
                Console.WriteLine($"Pivot table \"{pivotTable.Name}\" created at {pivotTableLocation}.");

                // Add fields to the pivot table.
                // The field names must match the column headers in the source range.
                // For this example we expect columns: "Category", "Year", "Amount".
                // Adjust the field names according to your actual data.
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Category");
                pivotTable.AddFieldToArea(PivotFieldType.Column, "Year");
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Amount");
                Console.WriteLine("Fields added to the pivot table (Row: Category, Column: Year, Data: Amount).");

                // Apply a built‑in style to the pivot table.
                pivotTable.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;
                Console.WriteLine("Pivot table style set to PivotTableStyleMedium9.");

                // Refresh and calculate the pivot table data.
                pivotTable.RefreshData();
                pivotTable.CalculateData();
                Console.WriteLine("Pivot table data refreshed and calculated.");

                // Save the modified workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved with pivot table to \"{outputPath}\".");

                // Clean up.
                workbook.Dispose();
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}