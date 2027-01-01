using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsMultipleSeriesFreezeRows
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

                // -------------------------------------------------
                // Populate sample data
                // -------------------------------------------------
                // Header row
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Series 1");
                sheet.Cells["C1"].PutValue("Series 2");
                sheet.Cells["D1"].PutValue("Series 3");

                // Data rows (rows 2‑5)
                string[] categories = { "Q1", "Q2", "Q3", "Q4" };
                int[,] values = {
                    { 120,  80, 150 },
                    { 140,  95, 130 },
                    { 160, 110, 170 },
                    { 180, 130, 190 }
                };

                for (int i = 0; i < categories.Length; i++)
                {
                    int row = i + 2; // Excel rows are 1‑based; Aspose.Cells uses 0‑based indexes internally
                    sheet.Cells[row - 1, 0].PutValue(categories[i]);          // Column A
                    sheet.Cells[row - 1, 1].PutValue(values[i, 0]);          // Column B
                    sheet.Cells[row - 1, 2].PutValue(values[i, 1]);          // Column C
                    sheet.Cells[row - 1, 3].PutValue(values[i, 2]);          // Column D
                }

                // -------------------------------------------------
                // Add a column chart
                // -------------------------------------------------
                // Parameters: type, topRow, leftColumn, bottomRow, rightColumn (zero‑based indexes)
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 8);
                Chart chart = sheet.Charts[chartIndex];

                // Add three series to the chart using the NSeries collection
                chart.NSeries.Add("B2:B5", true); // Series 1
                chart.NSeries.Add("C2:C5", true); // Series 2
                chart.NSeries.Add("D2:D5", true); // Series 3

                // Set the category (X‑axis) data
                chart.NSeries.CategoryData = "A2:A5";

                // Optionally give each series a name (displayed in the legend)
                chart.NSeries[0].Name = "Series 1";
                chart.NSeries[1].Name = "Series 2";
                chart.NSeries[2].Name = "Series 3";

                // -------------------------------------------------
                // Freeze rows that contain the series data
                // -------------------------------------------------
                // Freeze the header row (row 1) and the first column (column A)
                // FreezePanes(string cellName, int freezedRows, int freezedColumns) freezes panes at the specified cell.
                sheet.FreezePanes("B2", 1, 1); // Freeze first row and first column

                // -------------------------------------------------
                // Save the workbook
                // -------------------------------------------------
                string outputPath = "MultipleSeries_FrozenRows.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Output full exception details for debugging
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}