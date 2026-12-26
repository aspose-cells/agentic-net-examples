using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsChartDataLabelsFreeze
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // 2. Populate sample data that will be used for the chart
                // Header row
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                // Data rows
                sheet.Cells["A2"].PutValue("A");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["A3"].PutValue("B");
                sheet.Cells["B3"].PutValue(80);
                sheet.Cells["A4"].PutValue("C");
                sheet.Cells["B4"].PutValue(150);
                sheet.Cells["A5"].PutValue("D");
                sheet.Cells["B5"].PutValue(60);

                // 3. Add a column chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
                Chart chart = sheet.Charts[chartIndex];
                chart.Title.Text = "Sales by Category";

                // 4. Set the data source for the chart
                // Series values (B2:B5) and categories (A2:A5)
                chart.NSeries.Add("B2:B5", true);
                chart.NSeries.CategoryData = "A2:A5";

                // 5. Enable data labels for the first series
                Series series = chart.NSeries[0];
                DataLabels dataLabels = series.DataLabels;

                // Show the value of each point as a data label
                dataLabels.ShowValue = true;

                // Optional: customize appearance
                dataLabels.Position = LabelPositionType.OutsideEnd;
                dataLabels.Font.Color = System.Drawing.Color.DarkBlue;
                dataLabels.Font.IsBold = true;
                dataLabels.BackgroundMode = BackgroundMode.Transparent;

                // 6. Freeze the rows that contain the data labels (the data rows)
                // In this example we freeze the header row (row 1) so that category names stay visible.
                // FreezePanes(rowIndex, columnIndex, frozenRows, frozenColumns)
                // Row and column indexes are zero‑based. To freeze the first row, we freeze at cell A2 (row index 1).
                sheet.FreezePanes(1, 0, 1, 0); // Freeze top 1 row, no columns

                // 7. Save the workbook
                string outputPath = "ChartWithDataLabelsAndFreeze.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Data labels are enabled on the chart and the top row is frozen.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}