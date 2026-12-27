using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace UpdatePivotSourceData
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output workbook
            const string outputPath = "UpdatedPivotTable.xlsx";

            try
            {
                // Create a new workbook and get the first worksheet
                var workbook = new Workbook();
                var sheet = workbook.Worksheets[0];
                sheet.Name = "Sheet1";

                // -------------------------------------------------
                // Step 1: Populate initial source data (A1:C5)
                // -------------------------------------------------
                sheet.Cells["A1"].PutValue("Fruit");
                sheet.Cells["B1"].PutValue("Year");
                sheet.Cells["C1"].PutValue("Amount");

                string[] fruits = { "Apple", "Banana", "Cherry", "Date", "Elderberry" };
                int[] years = { 2020, 2020, 2021, 2021, 2022 };
                int[] amounts = { 50, 60, 70, 80, 90 };

                for (int i = 0; i < fruits.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2
                    sheet.Cells[row, 0].PutValue(fruits[i]);   // Column A
                    sheet.Cells[row, 1].PutValue(years[i]);    // Column B
                    sheet.Cells[row, 2].PutValue(amounts[i]);  // Column C
                }

                // -------------------------------------------------
                // Step 2: Create a PivotTable based on the initial range A1:C5
                // -------------------------------------------------
                // Add the pivot table at cell E2 with name "FruitPivot"
                int pivotIndex = sheet.PivotTables.Add("=Sheet1!A1:C5", "E2", "FruitPivot");
                var pivot = sheet.PivotTables[pivotIndex];

                // Add fields to the pivot table
                pivot.AddFieldToArea(PivotFieldType.Row, "Fruit");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

                // Refresh and calculate to ensure the pivot is populated
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // -------------------------------------------------
                // Step 3: Extend the source data (add rows A6:C10)
                // -------------------------------------------------
                string[] moreFruits = { "Fig", "Grape", "Honeydew", "Kiwi", "Lemon" };
                int[] moreYears = { 2022, 2022, 2023, 2023, 2023 };
                int[] moreAmounts = { 100, 110, 120, 130, 140 };

                for (int i = 0; i < moreFruits.Length; i++)
                {
                    int row = i + 7; // New data starts at row 7 (A7)
                    sheet.Cells[row, 0].PutValue(moreFruits[i]);   // Column A
                    sheet.Cells[row, 1].PutValue(moreYears[i]);    // Column B
                    sheet.Cells[row, 2].PutValue(moreAmounts[i]); // Column C
                }

                // -------------------------------------------------
                // Step 4: Redefine the PivotTable's source data to include the new rows
                // -------------------------------------------------
                // The new source range now covers rows 1 through 10 (A1:C10)
                // ChangeDataSource expects a string array; provide a single-element array.
                pivot.ChangeDataSource(new string[] { "Sheet1!A1:C10" });

                // Refresh and recalculate after changing the source
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // -------------------------------------------------
                // Step 5: Save the workbook
                // -------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("PivotTable source data has been updated to include rows A1:C10.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}