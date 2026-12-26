using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace ChartBackgroundDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "ChartBackgroundDemo.xlsx";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate sample data for the chart
                worksheet.Cells["A1"].PutValue(10);
                worksheet.Cells["A2"].PutValue(20);
                worksheet.Cells["A3"].PutValue(30);
                worksheet.Cells["B1"].PutValue(15);
                worksheet.Cells["B2"].PutValue(25);
                worksheet.Cells["B3"].PutValue(35);

                // Add a column chart to the worksheet
                int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 15, 7);
                Chart chart = worksheet.Charts[chartIndex];

                // Add the data series (A1:B3) and use categories from column A
                chart.NSeries.Add("A1:B3", true);

                // Set the chart background (Chart Area) to light gray
                chart.ChartArea.Area.FillFormat.FillType = FillType.Solid;
                chart.ChartArea.Area.BackgroundColor = Color.LightGray;

                // Remove any default fill from the Plot Area
                chart.PlotArea.Area.FillFormat.FillType = FillType.None;

                // Ensure each series does not have its own fill pattern
                foreach (Series series in chart.NSeries)
                {
                    series.Area.FillFormat.FillType = FillType.None;
                }

                // Save the workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error: " + ex.Message);
            }
        }
    }
}