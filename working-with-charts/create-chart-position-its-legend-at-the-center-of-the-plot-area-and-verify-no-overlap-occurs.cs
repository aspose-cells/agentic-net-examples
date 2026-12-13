// Title: Position a chart legend at the center of the plot area and verify it stays inside using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# place chart legend in the middle of the plot area | how to prevent chart legend from overlapping the plot area in Aspose.Cells | set legend size with WidthRatioToChart and HeightRatioToChart in Aspose.Cells | verify legend bounds are inside the inner plot area after positioning Aspose.Cells chart | center legend of a column chart using Aspose.Cells .NET API | calculate inner plot area ratios for legend placement Aspose.Cells
// Tags: center legend within plot area Aspose.Cells | set legend size using WidthRatioToChart Aspose.Cells | set legend position using XRatioToChart Aspose.Cells | validate legend inside inner plot area Aspose.Cells | column chart legend alignment .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartLegendCenterDemo
{
    // The example creates a workbook, adds a column chart with sample data, disables automatic legend sizing, defines the legend's width and height as percentages of the chart, computes the center of the inner plot area, positions the legend so its center aligns with that point, checks that the legend remains fully inside the plot area, and saves the result as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate sample data for the chart
                worksheet.Cells["A1"].PutValue("Category");
                worksheet.Cells["B1"].PutValue("Value");
                worksheet.Cells["A2"].PutValue("A");
                worksheet.Cells["B2"].PutValue(10);
                worksheet.Cells["A3"].PutValue("B");
                worksheet.Cells["B3"].PutValue(20);
                worksheet.Cells["A4"].PutValue("C");
                worksheet.Cells["B4"].PutValue(30);

                // Add a column chart to the worksheet
                int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
                Chart chart = worksheet.Charts[chartIndex];

                // Set the data range for the chart
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // Force calculation so that PlotArea inner ratios are available
                chart.Calculate();

                // Access PlotArea and Legend objects
                PlotArea plotArea = chart.PlotArea;
                Legend legend = chart.Legend;

                // Ensure the legend size is fixed (not automatic)
                legend.IsAutomaticSize = false;

                // Define legend size as a fraction of the chart area (adjust as needed)
                // Here we use 20% width and 15% height of the whole chart area
                legend.WidthRatioToChart = 0.20;
                legend.HeightRatioToChart = 0.15;

                // Compute the center of the *inner* plot area (the area that contains the plotted data)
                double plotCenterX = plotArea.InnerXRatioToChart + plotArea.InnerWidthRatioToChart / 2.0;
                double plotCenterY = plotArea.InnerYRatioToChart + plotArea.InnerHeightRatioToChart / 2.0;

                // Position the legend so that its center aligns with the plot area center
                legend.XRatioToChart = plotCenterX - legend.WidthRatioToChart / 2.0;
                legend.YRatioToChart = plotCenterY - legend.HeightRatioToChart / 2.0;

                // Verify that the legend does not exceed the bounds of the inner plot area
                bool isInsidePlotArea =
                    legend.XRatioToChart >= plotArea.InnerXRatioToChart &&
                    legend.YRatioToChart >= plotArea.InnerYRatioToChart &&
                    (legend.XRatioToChart + legend.WidthRatioToChart) <= (plotArea.InnerXRatioToChart + plotArea.InnerWidthRatioToChart) &&
                    (legend.YRatioToChart + legend.HeightRatioToChart) <= (plotArea.InnerYRatioToChart + plotArea.InnerHeightRatioToChart);

                Console.WriteLine("Legend positioned at center of plot area.");
                Console.WriteLine(isInsidePlotArea
                    ? "Verification passed: Legend is fully inside the plot area with no overlap."
                    : "Verification failed: Legend exceeds the plot area bounds.");

                // Save the workbook
                string outputPath = "ChartWithCenteredLegend.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
