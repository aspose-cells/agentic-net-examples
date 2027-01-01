using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing; // For FillPattern

namespace AddSeriesToChartExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // Populate sample data:
                // Column A – Category labels
                // Column B – Values for Series 1
                // Column C – Values for Series 2
                // ------------------------------------------------------------
                worksheet.Cells["A1"].PutValue("Category");
                worksheet.Cells["B1"].PutValue("Series 1");
                worksheet.Cells["C1"].PutValue("Series 2");

                string[] categories = { "Q1", "Q2", "Q3", "Q4" };
                double[] series1 = { 120, 150, 180, 200 };
                double[] series2 = { 80, 130, 160, 190 };

                for (int i = 0; i < categories.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2
                    worksheet.Cells[$"A{row}"].PutValue(categories[i]);
                    worksheet.Cells[$"B{row}"].PutValue(series1[i]);
                    worksheet.Cells[$"C{row}"].PutValue(series2[i]);
                }

                // ------------------------------------------------------------
                // Add a column chart to the worksheet
                // ------------------------------------------------------------
                int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart chart = worksheet.Charts[chartIndex];

                // Set the category (X‑axis) data for the chart
                chart.NSeries.CategoryData = "A2:A5";

                // ------------------------------------------------------------
                // Add the first series using a worksheet range as the data source
                // ------------------------------------------------------------
                chart.NSeries.Add("B2:B5", true);
                chart.NSeries[0].Name = "Series 1";

                // ------------------------------------------------------------
                // Add a new series to the same chart using another range
                // ------------------------------------------------------------
                chart.NSeries.Add("C2:C5", true);
                chart.NSeries[1].Name = "Series 2";

                // Optional: customize the appearance of the second series
                Series secondSeries = chart.NSeries[1];
                secondSeries.Area.FillFormat.Pattern = FillPattern.Solid;
                // If you wish to set a specific color, you can use a System.Drawing.Color value:
                // secondSeries.Area.FillFormat.ForeColor = System.Drawing.Color.LightGreen;

                // ------------------------------------------------------------
                // Save the workbook
                // ------------------------------------------------------------
                string outputPath = "ChartWithTwoSeries.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}