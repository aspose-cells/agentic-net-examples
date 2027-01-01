using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace StockChartDataLabelsDemo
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

                // ------------------------------------------------------------
                // Populate sample data for a stock chart (Date, Open, High, Low, Close)
                // ------------------------------------------------------------
                // Header row
                sheet.Cells["A1"].PutValue("Date");
                sheet.Cells["B1"].PutValue("Open");
                sheet.Cells["C1"].PutValue("High");
                sheet.Cells["D1"].PutValue("Low");
                sheet.Cells["E1"].PutValue("Close");

                // Sample data (5 days)
                DateTime startDate = new DateTime(2023, 1, 2);
                Random rnd = new Random();
                for (int i = 0; i < 5; i++)
                {
                    // Date
                    sheet.Cells[i + 1, 0].PutValue(startDate.AddDays(i));

                    // Generate realistic OHLC values
                    double open = rnd.Next(100, 150);
                    double high = open + rnd.Next(5, 20);
                    double low = open - rnd.Next(5, 20);
                    double close = rnd.Next((int)low, (int)high);

                    sheet.Cells[i + 1, 1].PutValue(open);
                    sheet.Cells[i + 1, 2].PutValue(high);
                    sheet.Cells[i + 1, 3].PutValue(low);
                    sheet.Cells[i + 1, 4].PutValue(close);
                }

                // ------------------------------------------------------------
                // Add a Stock chart (Open‑High‑Low‑Close) to the worksheet
                // ------------------------------------------------------------
                // Parameters: chart type, upper‑left row, upper‑left column, lower‑right row, lower‑right column
                int chartIndex = sheet.Charts.Add(ChartType.StockOpenHighLowClose, 7, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set the X (category) axis to the dates column
                chart.NSeries.CategoryData = "A2:A6";

                // Add four series: Open, High, Low, Close
                chart.NSeries.Add("B2:B6", true); // Open
                chart.NSeries.Add("C2:C6", true); // High
                chart.NSeries.Add("D2:D6", true); // Low
                chart.NSeries.Add("E2:E6", true); // Close

                // ------------------------------------------------------------
                // Enable data labels on each series and configure them to show High and Low values
                // ------------------------------------------------------------
                foreach (Series series in chart.NSeries)
                {
                    // For stock charts, setting IsAutoText to true lets Excel decide the label content.
                    DataLabels labels = series.DataLabels;
                    labels.IsAutoText = true;      // Use default automatic text (includes high/low for stock series)
                    labels.ShowValue = false;      // Hide generic value
                    labels.Position = LabelPositionType.Above; // Position labels above the points
                }

                // ------------------------------------------------------------
                // Save the workbook
                // ------------------------------------------------------------
                string outputPath = "StockChartWithHighLowLabels.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the stock chart:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}