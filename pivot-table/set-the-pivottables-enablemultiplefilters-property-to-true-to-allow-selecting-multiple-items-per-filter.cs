using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace EnableMultipleFiltersDemo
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

                // Populate sample data for the pivot table
                // Header row
                cells["A1"].PutValue("Fruit");
                cells["B1"].PutValue("Year");
                cells["C1"].PutValue("Amount");

                // Data rows
                string[] fruits = { "Grape", "Blueberry", "Kiwi", "Cherry" };
                int[] years = { 2020, 2021 };
                int startRow = 2;

                for (int i = 0; i < fruits.Length; i++)
                {
                    // First year
                    cells[$"A{startRow + i}"].PutValue(fruits[i]);
                    cells[$"B{startRow + i}"].PutValue(years[0]);
                    cells[$"C{startRow + i}"].PutValue(50 + i * 10);

                    // Second year
                    cells[$"A{startRow + i + fruits.Length}"].PutValue(fruits[i]);
                    cells[$"B{startRow + i + fruits.Length}"].PutValue(years[1]);
                    cells[$"C{startRow + i + fruits.Length}"].PutValue(90 + i * 10);
                }

                // Define the source data range for the pivot table
                string sourceRange = "A1:C9";

                // Add a pivot table to the worksheet
                // Destination cell where the pivot table will start
                string destinationCell = "E3";
                string pivotName = "FruitPivot";

                int pivotIndex = sheet.PivotTables.Add(sourceRange, destinationCell, pivotName);
                PivotTable pivotTable = sheet.PivotTables[pivotIndex];

                // Enable multiple filters per field
                // This property allows users to select multiple items in a filter dropdown
                pivotTable.AllowMultipleFiltersPerField = true;

                // Add fields to the pivot table
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Fruit");
                pivotTable.AddFieldToArea(PivotFieldType.Column, "Year");
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Amount");

                // Refresh and calculate the pivot table data
                pivotTable.RefreshData();
                pivotTable.CalculateData();

                // Save the workbook to a file
                string outputPath = "EnableMultipleFiltersPivot.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("PivotTable property 'AllowMultipleFiltersPerField' is set to true.");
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