using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace PivotChartExportDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Output file names (will be created in the program's working directory)
            const string workbookPath = "PivotChartDemo.xlsx";
            const string chartImagePath = "PivotChart.png";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // 2. Populate sample data for the pivot table
                // Header row
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Year");
                sheet.Cells["C1"].PutValue("Sales");

                // Sample rows
                string[] categories = { "Apple", "Orange", "Banana", "Apple", "Orange", "Banana", "Apple", "Orange", "Banana" };
                int[] years = { 2020, 2020, 2020, 2021, 2021, 2021, 2022, 2022, 2022 };
                int[] sales = { 120, 150, 200, 130, 160, 210, 140, 170, 220 };

                for (int i = 0; i < categories.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2 (A2)
                    sheet.Cells[row, 0].PutValue(categories[i]); // Column A
                    sheet.Cells[row, 1].PutValue(years[i]);      // Column B
                    sheet.Cells[row, 2].PutValue(sales[i]);     // Column C
                }

                // 3. Add a pivot table based on the data range A1:C10
                // The pivot table will be placed starting at cell E3
                int pivotIndex = sheet.PivotTables.Add("A1:C10", "E3", "SalesPivot");
                PivotTable pivotTable = sheet.PivotTables[pivotIndex];

                // Configure the pivot fields
                // Row field: Category (field index 0)
                pivotTable.AddFieldToArea(PivotFieldType.Row, 0);
                // Column field: Year (field index 1)
                pivotTable.AddFieldToArea(PivotFieldType.Column, 1);
                // Data field: Sales (field index 2)
                pivotTable.AddFieldToArea(PivotFieldType.Data, 2);

                // Optional: give the data field a friendly name
                pivotTable.DataFields[0].Name = "Total Sales";

                // Refresh and calculate the pivot data
                pivotTable.RefreshData();
                pivotTable.CalculateData();

                // 4. Add a chart that will be linked to the pivot table (PivotChart)
                // Place the chart at rows 15‑30 and columns B‑H
                int chartIndex = sheet.Charts.Add(ChartType.Column, 15, 1, 30, 7);
                Chart chart = sheet.Charts[chartIndex];

                // Link the chart to the pivot table using the PivotSource property
                // The format is "SheetName!PivotTableName"
                chart.PivotSource = $"{sheet.Name}!{pivotTable.Name}";

                // Refresh the chart so it reads data from the pivot table
                chart.RefreshPivotData();

                // 5. Save the workbook (optional, but useful for verification)
                workbook.Save(workbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{workbookPath}'.");

                // 6. Export the chart as a PNG image
                chart.ToImage(chartImagePath, ImageType.Png);
                Console.WriteLine($"Pivot chart exported as PNG to '{chartImagePath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the pivot chart:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}