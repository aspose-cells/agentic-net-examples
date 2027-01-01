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
            Worksheet sheet = workbook.Worksheets[0];

            // Populate sample data for the chart
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["B1"].PutValue("Value");
            sheet.Cells["A2"].PutValue("A");
            sheet.Cells["A3"].PutValue("B");
            sheet.Cells["A4"].PutValue("C");
            sheet.Cells["B2"].PutValue(10);
            sheet.Cells["B3"].PutValue(20);
            sheet.Cells["B4"].PutValue(30);

            // Add a column chart
            // Parameters: type, upper left row, upper left column, lower right row, lower right column
            int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
            Chart chart = sheet.Charts[chartIndex];

            // Set the data range for the chart
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries.CategoryData = "A2:A4";

            // Enable data labels for the first series
            DataLabels seriesLabels = chart.NSeries[0].DataLabels;
            seriesLabels.ShowValue = true;
            seriesLabels.Position = LabelPositionType.Center;

            // Disable auto‑resize so we can control the label size manually
            foreach (ChartPoint point in chart.NSeries[0].Points)
            {
                point.DataLabels.IsResizeShapeToFitText = false;
            }

            // -----------------------------------------------------------------
            // Step 1: Record the original chart width and set initial label size
            // -----------------------------------------------------------------
            // ChartArea.Width is measured in pixels
            double originalChartWidth = chart.ChartArea.Width;
            const double labelWidthProportion = 0.10; // 10% of chart width
            double initialLabelWidth = originalChartWidth * labelWidthProportion;

            // Apply the initial width to every data label
            foreach (ChartPoint point in chart.NSeries[0].Points)
            {
                point.DataLabels.Width = (int)Math.Round(initialLabelWidth);
            }

            // ---------------------------------------------------------------
            // Step 2: Increase the chart width (e.g., by 50%) and resize labels
            // ---------------------------------------------------------------
            double newChartWidth = originalChartWidth * 1.5; // 150% of original
            chart.ChartArea.Width = (int)Math.Round(newChartWidth);

            // Re‑calculate label width using the same proportion
            double newLabelWidth = newChartWidth * labelWidthProportion;

            // Apply the new width to each data label
            foreach (ChartPoint point in chart.NSeries[0].Points)
            {
                point.DataLabels.Width = (int)Math.Round(newLabelWidth);
            }

            // Save the workbook to verify the result
            workbook.Save("ResizedDataLabelsChart.xlsx");
            Console.WriteLine("Workbook saved as ResizedDataLabelsChart.xlsx");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}