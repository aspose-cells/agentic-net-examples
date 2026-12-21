// Title: Resize data label shapes for a line chart with large markers using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set custom width and height for data labels on a line chart | Resize individual data label shapes after enabling large markers in an Aspose.Cells line chart | Prevent automatic resizing of chart point data labels in Aspose.Cells .NET | Change font size and border of data labels for a line chart series using Aspose.Cells | How to adjust data label dimensions for each point in a line chart with markers in C#
// Tags: resize chart data label shape Aspose.Cells | set data label dimensions C# | line chart large markers Aspose.Cells | disable auto resize data labels Aspose.Cells | apply font border to chart data labels

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace ResizeDataLabelShapes
{
    // The example creates a workbook, adds a line chart with large circular markers, enables data labels, and iterates over each chart point to turn off automatic shape resizing, assign explicit width (80) and height (30), adjust font size and color, apply a solid fill and visible border, then saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the line chart
                sheet.Cells["A1"].PutValue("Month");
                sheet.Cells["B1"].PutValue("Sales");

                sheet.Cells["A2"].PutValue("Jan");
                sheet.Cells["A3"].PutValue("Feb");
                sheet.Cells["A4"].PutValue("Mar");
                sheet.Cells["A5"].PutValue("Apr");
                sheet.Cells["A6"].PutValue("May");

                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["B3"].PutValue(150);
                sheet.Cells["B4"].PutValue(180);
                sheet.Cells["B5"].PutValue(130);
                sheet.Cells["B6"].PutValue(170);

                // Add a line chart with data markers
                int chartIndex = sheet.Charts.Add(ChartType.LineWithDataMarkers, 8, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data range for the chart
                chart.NSeries.Add("B2:B6", true);
                chart.NSeries.CategoryData = "A2:A6";

                // Configure the series marker (large size)
                Series series = chart.NSeries[0];
                series.Marker.MarkerStyle = ChartMarkerType.Circle;
                series.Marker.MarkerSize = 20; // Large marker size

                // Enable data labels for the series
                DataLabels dataLabels = series.DataLabels;
                dataLabels.ShowValue = true;
                dataLabels.Position = LabelPositionType.Above; // Position above the point
                dataLabels.IsAutoText = true;

                // Resize each data label shape individually
                foreach (ChartPoint point in series.Points)
                {
                    // Prevent the shape from auto‑resizing to fit the text
                    point.DataLabels.IsResizeShapeToFitText = false;

                    // Set explicit width and height (in points)
                    point.DataLabels.Width = 80;   // Width of the label shape
                    point.DataLabels.Height = 30;  // Height of the label shape

                    // Optional: adjust font size for better readability
                    point.DataLabels.Font.Size = 10;
                    point.DataLabels.Font.Color = Color.Black;

                    // Optional: set a background fill for the label shape
                    point.DataLabels.Area.FillFormat.Pattern = FillPattern.Solid;
                    // ForeColor property may not be available in some versions; omitted for compatibility
                    point.DataLabels.Border.IsVisible = true;
                    point.DataLabels.Border.Color = Color.Gray;
                }

                // Save the workbook
                string outputPath = "LineChart_WithResizedDataLabels.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
