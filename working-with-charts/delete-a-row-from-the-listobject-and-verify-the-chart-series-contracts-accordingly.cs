using System;
using Aspose.Cells;
using Aspose.Cells.Tables;
using Aspose.Cells.Charts;

namespace DeleteRowFromListObjectAndVerifyChart
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path where the workbook will be saved
                const string outputPath = "ListObjectRowDeletionDemo.xlsx";

                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate worksheet with sample data (header + 5 data rows)
                // Header
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");

                // Data rows
                string[] categories = { "A", "B", "C", "D", "E" };
                int[] values = { 10, 20, 30, 40, 50 };

                for (int i = 0; i < categories.Length; i++)
                {
                    sheet.Cells[i + 1, 0].PutValue(categories[i]); // Column A
                    sheet.Cells[i + 1, 1].PutValue(values[i]);   // Column B
                }

                // 3. Convert the range into a ListObject (table)
                // Table will cover A1:B6 (header + 5 rows)
                ListObjectCollection tables = sheet.ListObjects;
                int tableIndex = tables.Add(0, 0, categories.Length, 1, true);
                ListObject table = tables[tableIndex];
                table.DisplayName = "SampleTable";
                table.ShowTotals = true;
                table.ListColumns[1].TotalsCalculation = TotalsCalculation.Sum; // Sum of column B

                // 4. Add a column chart that references the table data
                // Chart will be placed somewhere below the table
                int chartIndex = sheet.Charts.Add(ChartType.Column, 8, 0, 22, 10);
                Chart chart = sheet.Charts[chartIndex];
                // Use structured table references for values; categories are taken from the first column automatically
                chart.NSeries.Add("=SampleTable[Value]", true);
                chart.Title.Text = "Category vs Value";
                chart.ShowLegend = false;

                // Capture the series formula before row deletion for verification
                string beforeValuesFormula = chart.NSeries[0].Values;
                Console.WriteLine("Before deletion:");
                Console.WriteLine($"  Values range : {beforeValuesFormula}");

                // 5. Delete the third data row (row with index 3 in the worksheet, i.e., Category "C")
                // The data rows start at row index 1 (because row 0 is header)
                int rowToDelete = table.StartRow + 2; // Header + 2 data rows = third data row
                sheet.Cells.DeleteRow(rowToDelete);

                // After deleting a row, the table automatically resizes.
                // Force recalculation to ensure formulas are up‑to‑date.
                workbook.CalculateFormula();

                // 6. Verify that the chart series have contracted (range should have one less row)
                string afterValuesFormula = chart.NSeries[0].Values;
                Console.WriteLine("\nAfter deletion:");
                Console.WriteLine($"  Values range : {afterValuesFormula}");

                // Output the actual data range of the table to demonstrate contraction
                Console.WriteLine($"\nTable data range after deletion: {table.DataRange.RefersTo}");
                Console.WriteLine($"Table start row: {table.StartRow}, end row: {table.EndRow}");

                // 7. Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}