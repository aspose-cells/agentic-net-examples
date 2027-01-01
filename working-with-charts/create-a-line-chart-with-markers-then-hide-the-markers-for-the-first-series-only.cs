// Title: Create a line chart with data markers and hide markers for the first series using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# hide markers for a specific series in a line chart | How to set marker style to none for the first series in a line chart with Aspose.Cells | C# example of line chart with data markers where first series markers are hidden | Aspose.Cells line chart customize markers per series C# | Remove markers from first series only in Aspose.Cells line chart
// Tags: line chart with data markers Aspose.Cells C# | first series marker visibility Aspose.Cells | series-specific marker style Aspose.Cells | ChartMarkerType.None implementation Aspose.Cells | adding multiple series to line chart Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsLineChartExample
{
    // The sample creates a new workbook, fills it with category and two data series, adds a LineWithDataMarkers chart, assigns category data, adds both series, sets the first series' marker style to ChartMarkerType.None to hide its markers, customizes the second series with circular blue markers, defines chart and axis titles, and saves the workbook as an Excel file.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate sample data
            // Column A: Categories
            // Column B: Series 1 values
            // Column C: Series 2 values
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["B1"].PutValue("Series 1");
            sheet.Cells["C1"].PutValue("Series 2");

            sheet.Cells["A2"].PutValue("Jan");
            sheet.Cells["A3"].PutValue("Feb");
            sheet.Cells["A4"].PutValue("Mar");
            sheet.Cells["A5"].PutValue("Apr");

            sheet.Cells["B2"].PutValue(10);
            sheet.Cells["B3"].PutValue(20);
            sheet.Cells["B4"].PutValue(15);
            sheet.Cells["B5"].PutValue(25);

            sheet.Cells["C2"].PutValue(12);
            sheet.Cells["C3"].PutValue(18);
            sheet.Cells["C4"].PutValue(22);
            sheet.Cells["C5"].PutValue(28);

            // Add a line chart with data markers
            // Position the chart from row 7, column 0 to row 25, column 10
            int chartIndex = sheet.Charts.Add(ChartType.LineWithDataMarkers, 7, 0, 25, 10);
            Chart chart = sheet.Charts[chartIndex];

            // Set the category (X‑axis) data for the chart
            chart.NSeries.CategoryData = "A2:A5";

            // Add the first series (Series 1)
            int series1Index = chart.NSeries.Add("B2:B5", true);
            chart.NSeries[series1Index].Name = "Series 1";

            // Add the second series (Series 2)
            int series2Index = chart.NSeries.Add("C2:C5", true);
            chart.NSeries[series2Index].Name = "Series 2";

            // Hide markers for the first series only
            // Setting the marker style to None removes the markers
            chart.NSeries[series1Index].Marker.MarkerStyle = ChartMarkerType.None;

            // (Optional) Customize the second series markers to demonstrate they are still visible
            chart.NSeries[series2Index].Marker.MarkerStyle = ChartMarkerType.Circle;
            chart.NSeries[series2Index].Marker.MarkerSize = 8;
            chart.NSeries[series2Index].Marker.ForegroundColor = System.Drawing.Color.Blue;

            // Set chart title and axis titles
            chart.Title.Text = "Line Chart with Markers (First Series Markers Hidden)";
            chart.CategoryAxis.Title.Text = "Month";
            chart.ValueAxis.Title.Text = "Value";

            // Save the workbook
            string outputPath = "LineChartHideFirstSeriesMarkers.xlsx";
            workbook.Save(outputPath);

            Console.WriteLine($"Workbook saved to {outputPath}");
        }
    }
}
