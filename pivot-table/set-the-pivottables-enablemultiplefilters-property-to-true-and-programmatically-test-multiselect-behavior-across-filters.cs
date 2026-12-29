using System;
using System.IO;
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
                // ------------------------------------------------------------
                // 1. Create a new workbook and fill it with sample data
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header row
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("SubCategory");
                cells["C1"].PutValue("Year");
                cells["D1"].PutValue("Sales");

                // Sample data (Category, SubCategory, Year, Sales)
                string[,] data = new string[,]
                {
                    { "Fruit", "Apple",  "2020", "120" },
                    { "Fruit", "Banana", "2020", "150" },
                    { "Fruit", "Apple",  "2021", "130" },
                    { "Fruit", "Banana", "2021", "160" },
                    { "Vegetable", "Carrot", "2020", "80" },
                    { "Vegetable", "Carrot", "2021", "90" },
                    { "Vegetable", "Broccoli", "2020", "70" },
                    { "Vegetable", "Broccoli", "2021", "85" }
                };

                for (int i = 0; i < data.GetLength(0); i++)
                {
                    int row = i + 2; // data starts at row 2 (A2)
                    cells[$"A{row}"].PutValue(data[i, 0]);
                    cells[$"B{row}"].PutValue(data[i, 1]);
                    cells[$"C{row}"].PutValue(int.Parse(data[i, 2]));
                    cells[$"D{row}"].PutValue(double.Parse(data[i, 3]));
                }

                // ------------------------------------------------------------
                // 2. Create a PivotTable based on the data range
                // ------------------------------------------------------------
                PivotTableCollection pivots = sheet.PivotTables;
                PivotTableCreateOptions options = new PivotTableCreateOptions
                {
                    IsXlsClassic = true // retain classic behavior
                };
                // The Add method with options returns a PivotTable directly
                PivotTable pivot = pivots.Add("=Sheet1!A1:D9", 2, 5, options);

                // Add fields to the PivotTable
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Row, "SubCategory");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // ------------------------------------------------------------
                // 3. Enable multiple filters per field
                // ------------------------------------------------------------
                pivot.AllowMultipleFiltersPerField = true;

                // ------------------------------------------------------------
                // 4. Refresh and calculate the PivotTable
                // ------------------------------------------------------------
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // ------------------------------------------------------------
                // 5. Verify that the multiple‑filter setting is active
                // ------------------------------------------------------------
                Console.WriteLine("=== Multi‑Select Filter Verification ===");
                Console.WriteLine($"AllowMultipleFiltersPerField: {pivot.AllowMultipleFiltersPerField}");

                // ------------------------------------------------------------
                // 6. Save the workbook
                // ------------------------------------------------------------
                string outFile = "EnableMultipleFiltersDemo.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outFile}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}