using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using System.Drawing;

namespace EnableStockChartDataLabels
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
                // Populate sample data for a stock chart
                // ------------------------------------------------------------
                // Column A : Stock symbols (categories)
                // Column B : Stock prices (values)
                // Column C : Dates (source for data labels)
                // ------------------------------------------------------------
                sheet.Cells["A1"].PutValue("Symbol");
                sheet.Cells["B1"].PutValue("Price");
                sheet.Cells["C1"].PutValue("Date");

                // Sample rows
                sheet.Cells["A2"].PutValue("MSFT");
                sheet.Cells["A3"].PutValue("AAPL");
                sheet.Cells["A4"].PutValue("GOOG");
                sheet.Cells["A5"].PutValue("AMZN");

                sheet.Cells["B2"].PutValue(210.15);
                sheet.Cells["B3"].PutValue(150.30);
                sheet.Cells["B4"].PutValue(1120.55);
                sheet.Cells["B5"].PutValue(1900.80);

                // Date values – ensure they are stored as DateTime objects
                sheet.Cells["C2"].PutValue(new DateTime(2023, 1, 15));
                sheet.Cells["C3"].PutValue(new DateTime(2023, 2, 10));
                sheet.Cells["C4"].PutValue(new DateTime(2023, 3, 5));
                sheet.Cells["C5"].PutValue(new DateTime(2023, 4, 20));

                // Apply a date number format to the date column (optional, for visual clarity)
                Style dateStyle = workbook.CreateStyle();
                dateStyle.Custom = "mm-dd-yyyy";
                StyleFlag dateFlag = new StyleFlag { NumberFormat = true };
                sheet.Cells.CreateRange("C2:C5").ApplyStyle(dateStyle, dateFlag);

                // ------------------------------------------------------------
                // Add a chart (using Column chart as a substitute for Stock chart)
                // ------------------------------------------------------------
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
                Chart stockChart = sheet.Charts[chartIndex];

                // Set the data source for the series (prices) and categories (symbols)
                stockChart.NSeries.Add("B2:B5", true);
                stockChart.NSeries.CategoryData = "A2:A5";

                // ------------------------------------------------------------
                // Enable data labels and link them to the date range
                // ------------------------------------------------------------
                Series series = stockChart.NSeries[0];

                // Show data labels using cell range for label text
                series.DataLabels.ShowCellRange = true;
                series.DataLabels.LinkedSource = "C2:C5";        // Date range to source labels from
                series.DataLabels.NumberFormat = "mm-dd-yyyy"; // Ensure dates are displayed correctly
                series.DataLabels.IsAutoText = true;           // Let the chart auto‑generate label text
                series.DataLabels.Position = LabelPositionType.Above;

                // Optional visual tweaks
                series.DataLabels.Font.Color = Color.DarkBlue;
                series.DataLabels.Font.Size = 10;
                series.DataLabels.BackgroundMode = BackgroundMode.Transparent;

                // ------------------------------------------------------------
                // Save the workbook
                // ------------------------------------------------------------
                string outputPath = "StockChartWithDateLabels.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}