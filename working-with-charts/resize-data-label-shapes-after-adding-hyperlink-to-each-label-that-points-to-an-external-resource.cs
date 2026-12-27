using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate sample data for the chart
            worksheet.Cells["A1"].PutValue("Category");
            worksheet.Cells["B1"].PutValue("Value");
            for (int row = 2; row <= 5; row++)
            {
                worksheet.Cells[$"A{row}"].PutValue($"Item {row - 1}");
                worksheet.Cells[$"B{row}"].PutValue(row * 10);
            }

            // Add a column chart to the worksheet
            int chartIndex = worksheet.Charts.Add(ChartType.Column, 7, 0, 25, 10);
            Chart chart = worksheet.Charts[chartIndex];
            chart.NSeries.Add("B2:B5", true);
            chart.NSeries.CategoryData = "A2:A5";

            // Configure data labels for the first series
            Series series = chart.NSeries[0];
            series.DataLabels.ShowValue = true;
            series.DataLabels.Position = LabelPositionType.OutsideEnd;

            // Iterate through each point in the series
            for (int i = 0; i < series.Points.Count; i++)
            {
                ChartPoint point = series.Points[i];
                DataLabels dataLabel = point.DataLabels;

                // Disable automatic resizing to fit text
                dataLabel.IsResizeShapeToFitText = false;

                // Set a custom size for the label shape (using ratio properties)
                dataLabel.WidthRatioToChart = 0.08;   // approx. 80 points relative to chart width
                dataLabel.HeightRatioToChart = 0.03;  // approx. 30 points relative to chart height

                // Add a hyperlink to the corresponding cell (B column)
                try
                {
                    string url = $"https://example.com/item{i + 1}";
                    // Row index in the worksheet is zero‑based; column B is index 1
                    // Hyperlinks.Add(firstRow, firstColumn, totalRows, totalColumns, url)
                    worksheet.Hyperlinks.Add(i + 1, 1, 1, 1, url);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to add hyperlink for point {i + 1}: {ex.Message}");
                }
            }

            // Save the workbook
            string outputPath = "ChartDataLabelsWithHyperlink.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}