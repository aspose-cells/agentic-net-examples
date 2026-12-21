// Title: Generate a pivot chart linked to a pivot table and save the workbook as ODS using Aspose.Cells for .NET (C#)
// Common Searches: how to create a pivot chart linked to a pivot table and export to ODS with Aspose.Cells in C# | Aspose.Cells C# add pivot table, bind column chart to pivot cache and save as ODS | C# code to generate a pivot table and associated chart then save workbook in ODS format using Aspose.Cells | export pivot chart and pivot table to OpenDocument Spreadsheet using Aspose.Cells for .NET | Aspose.Cells example for creating pivot chart from data range and saving as .ods file
// Tags: pivot chart from pivot table Aspose.Cells | export ODS workbook with chart Aspose.Cells | programmatic pivot table creation Aspose.Cells C# | bind chart series to pivot cache Aspose.Cells | save OpenDocument spreadsheet Aspose.Cells C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Charts;

namespace PivotChartToOdsDemo
{
    // The sample builds a new workbook, fills it with fruit sales data, creates a pivot table, adds a column chart bound to the pivot table's data cache, and then saves the entire workbook as an ODS file using Aspose.Cells for .NET.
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

                // -------------------------------------------------
                // Populate sample data for the pivot table
                // -------------------------------------------------
                // Header row
                cells["A1"].PutValue("Fruit");
                cells["B1"].PutValue("Year");
                cells["C1"].PutValue("Amount");

                // Data rows
                string[] fruits = { "Apple", "Banana", "Cherry", "Apple", "Banana", "Cherry", "Apple", "Banana", "Cherry" };
                int[] years =   { 2020,   2020,   2020,   2021,   2021,   2021,   2022,   2022,   2022 };
                int[] amounts = { 50,    60,    70,    80,    90,    100,   110,   120,   130 };

                for (int i = 0; i < fruits.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2 (1‑based in Excel)
                    cells[$"A{row}"].PutValue(fruits[i]);
                    cells[$"B{row}"].PutValue(years[i]);
                    cells[$"C{row}"].PutValue(amounts[i]);
                }

                // -------------------------------------------------
                // Add a PivotTable based on the data range
                // -------------------------------------------------
                PivotTableCollection pivotTables = sheet.PivotTables;

                // Add pivot table at cell E5 (row 4, column 4 – zero based)
                int pivotIndex = pivotTables.Add("=Sheet1!A1:C9", 4, 4, "FruitPivot");
                PivotTable pivotTable = pivotTables[pivotIndex];

                // Add fields to the pivot table
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Fruit");
                pivotTable.AddFieldToArea(PivotFieldType.Column, "Year");
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Amount");

                // Optional: set a style for the pivot table
                pivotTable.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // Refresh the cache and calculate data
                pivotTable.PivotCache.Refresh();
                pivotTable.CalculateData();

                // -------------------------------------------------
                // Add a Pivot Chart linked to the PivotTable
                // -------------------------------------------------
                // Add a chart (positioned at rows 20‑35, columns B‑F)
                int chartIndex = sheet.Charts.Add(ChartType.Column, 20, 1, 35, 6);
                Chart chart = sheet.Charts[chartIndex];

                // Build the data range string for the pivot table's data body
                string dataRange = $"=Sheet1!{GetCellName(pivotTable.DataBodyRange.StartRow, pivotTable.DataBodyRange.StartColumn)}:" +
                                   $"{GetCellName(pivotTable.DataBodyRange.EndRow, pivotTable.DataBodyRange.EndColumn)}";

                // Bind the chart to the pivot table data
                chart.NSeries.Add(dataRange, true);

                // Set chart title and appearance
                chart.Title.Text = "Fruit Sales Pivot Chart";
                chart.Legend.Position = LegendPositionType.Right;
                chart.PlotArea.Border.IsVisible = false;

                // -------------------------------------------------
                // Save the workbook as an ODS file
                // -------------------------------------------------
                string outputPath = "PivotChartDemo.ods";

                // Ensure the output directory exists (if a directory is specified)
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Ods);
                Console.WriteLine($"Workbook with pivot table and linked pivot chart saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }

        // Helper to convert zero‑based row/column indexes to Excel cell name (e.g., 0,0 -> A1)
        private static string GetCellName(int rowIndex, int columnIndex)
        {
            const string letters = "ABCDEFGHIJKLMNOPQRSTUVWXYZ";
            string columnName = "";
            int col = columnIndex;

            do
            {
                columnName = letters[col % 26] + columnName;
                col = col / 26 - 1;
            } while (col >= 0);

            // Excel rows are 1‑based
            return columnName + (rowIndex + 1);
        }
    }
}
