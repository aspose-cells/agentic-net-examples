// Title: Generate an Excel progress bar using a stacked bar chart with a hidden series in Aspose.Cells for .NET (C#)
// Common Searches: how to build a progress bar chart in Excel with Aspose.Cells C# | Aspose.Cells stacked bar chart with invisible remainder series | create a task completion bar chart using Aspose.Cells .NET | set chart axis range 0 to 100 in Aspose.Cells C# | make a series transparent in Aspose.Cells stacked bar chart
// Tags: stacked bar chart hidden series Aspose.Cells | Excel progress bar visualization Aspose.Cells C# | configure chart value axis 0-100 Aspose.Cells | transparent second series formatting Aspose.Cells | disable legend and border Aspose.Cells chart

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ProgressBarChartDemo
{
    // The example creates a new workbook, populates task names and completion percentages, calculates remaining percentages, adds a stacked bar chart, includes a visible 'Completed' series and a hidden 'Remaining' series, formats the completed series with a green fill, makes the remaining series fully transparent, sets the value axis to a 0‑100 range, hides the legend and chart borders, and saves the file as ProgressBarChart.xlsx.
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
                // 1. Populate data for the progress bar
                // -------------------------------------------------
                // Categories (tasks)
                cells["A1"].PutValue("Task");
                cells["A2"].PutValue("Task 1");
                cells["A3"].PutValue("Task 2");
                cells["A4"].PutValue("Task 3");

                // Completed percentage (0‑100)
                cells["B1"].PutValue("Completed");
                cells["B2"].PutValue(30);   // 30%
                cells["B3"].PutValue(70);   // 70%
                cells["B4"].PutValue(45);   // 45%

                // Remaining percentage (calculated as 100 - Completed)
                cells["C1"].PutValue("Remaining");
                cells["C2"].Formula = "=100-B2";
                cells["C3"].Formula = "=100-B3";
                cells["C4"].Formula = "=100-B4";

                // Ensure formulas are calculated
                workbook.CalculateFormula();

                // -------------------------------------------------
                // 2. Add a stacked bar chart
                // -------------------------------------------------
                // Parameters: chart type, upper left row/col, lower right row/col
                int chartUpperLeftRow = 6;
                int chartUpperLeftColumn = 0;
                int chartLowerRightRow = 20;
                int chartLowerRightColumn = 10;

                // Add the chart (Charts.Add returns the chart index)
                int chartIndex = sheet.Charts.Add(ChartType.BarStacked,
                    chartUpperLeftRow, chartUpperLeftColumn,
                    chartLowerRightRow, chartLowerRightColumn);
                Chart chart = sheet.Charts[chartIndex];

                // Set chart title
                chart.Title.Text = "Progress Bar";
                chart.Title.Font.IsBold = true;
                chart.Title.Font.Size = 12;

                // Hide legend (not needed for a simple progress bar)
                chart.ShowLegend = false;

                // -------------------------------------------------
                // 3. Add series: Completed (visible) and Remaining (invisible)
                // -------------------------------------------------
                // Completed series (visible)
                chart.NSeries.Add("B2:B4", true);
                // Remaining series (invisible but needed for stacking)
                chart.NSeries.Add("C2:C4", true);

                // -------------------------------------------------
                // 4. Format the series
                // -------------------------------------------------
                // First series – the visible part of the progress bar
                Series completedSeries = chart.NSeries[0];
                completedSeries.Name = "Completed";
                completedSeries.Area.ForegroundColor = Color.Green; // Bar colour
                completedSeries.Border.IsVisible = false;           // No border

                // Second series – the hidden remainder part
                Series remainingSeries = chart.NSeries[1];
                remainingSeries.Name = "Remaining";
                remainingSeries.Area.Transparency = 100;            // Fully transparent
                remainingSeries.Border.IsVisible = false;

                // -------------------------------------------------
                // 5. Adjust axes to look like a progress bar
                // -------------------------------------------------
                // Category (Y) axis – show task names
                Axis categoryAxis = chart.CategoryAxis;
                categoryAxis.IsVisible = true;
                categoryAxis.TickLabelPosition = TickLabelPositionType.Low;

                // Value (X) axis – show 0‑100 range, hide gridlines
                Axis valueAxis = chart.ValueAxis;
                valueAxis.MinValue = 0;
                valueAxis.MaxValue = 100;
                valueAxis.IsVisible = true;
                valueAxis.MajorTickMark = TickMarkType.None;
                valueAxis.MinorTickMark = TickMarkType.None;
                valueAxis.MajorGridLines.IsVisible = false;
                valueAxis.MinorGridLines.IsVisible = false;

                // Remove chart border for a cleaner look
                chart.PlotArea.Border.IsVisible = false;

                // -------------------------------------------------
                // 6. Save the workbook
                // -------------------------------------------------
                string outputPath = "ProgressBarChart.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
