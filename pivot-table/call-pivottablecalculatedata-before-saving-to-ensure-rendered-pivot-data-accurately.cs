using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableCalculateDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // -----------------------------------------------------------------
                // 2. Populate sample data for the pivot table.
                // -----------------------------------------------------------------
                // Header row
                cells["A1"].PutValue("Fruit");
                cells["B1"].PutValue("Year");
                cells["C1"].PutValue("Amount");

                // Data rows
                string[] fruits = { "Grape", "Blueberry", "Kiwi", "Cherry", "Grape", "Blueberry", "Kiwi", "Cherry" };
                int[] years = { 2020, 2020, 2020, 2020, 2021, 2021, 2021, 2021 };
                int[] amounts = { 50, 60, 70, 80, 90, 100, 110, 120 };

                for (int i = 0; i < fruits.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2 (A2, B2, C2)
                    cells[$"A{row}"].PutValue(fruits[i]);
                    cells[$"B{row}"].PutValue(years[i]);
                    cells[$"C{row}"].PutValue(amounts[i]);
                }

                // -----------------------------------------------------------------
                // 3. Add a pivot table based on the data range.
                // -----------------------------------------------------------------
                // Define the source range (including headers)
                string sourceRange = "=Sheet1!A1:C9";

                // Destination cell for the top‑left corner of the pivot table
                string destinationCell = "E12";

                // Add the pivot table to the worksheet
                int pivotIndex = sheet.PivotTables.Add(sourceRange, destinationCell, "FruitYearPivot");
                PivotTable pivot = sheet.PivotTables[pivotIndex];

                // -----------------------------------------------------------------
                // 4. Configure the pivot fields (rows, columns, data).
                // -----------------------------------------------------------------
                pivot.AddFieldToArea(PivotFieldType.Row, "Fruit");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

                // Optional: set a style for better visual appearance
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium10;

                // -----------------------------------------------------------------
                // 5. Refresh the pivot cache and calculate the pivot data.
                // -----------------------------------------------------------------
                // RefreshData gathers source data into the internal cache.
                pivot.RefreshData();

                // CalculateData writes the calculated results from the cache into the worksheet.
                // This step is crucial; without it, cell values inside the pivot range may be incorrect.
                pivot.CalculateData();

                // -----------------------------------------------------------------
                // 6. Save the workbook.
                // -----------------------------------------------------------------
                string outputPath = "PivotTableOutput.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Any exception is reported to the console – failures are never hidden.
                Console.Error.WriteLine("An error occurred while creating the pivot table:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}