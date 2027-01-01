// Title: Change a single chart series to a line type while keeping other series as columns with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# change only one series to line chart in a column chart | how to set mixed column and line series in an Aspose.Cells workbook | programmatically convert second series to line type using Aspose.Cells Chart API | customize markers for a line series in a mixed chart with Aspose.Cells .NET | set series type to ChartType.Line for specific series Aspose.Cells
// Tags: change series type ChartType.Line Aspose.Cells | mixed column and line chart Aspose.Cells .NET | customize series markers Aspose.Cells | programmatic chart series conversion Aspose.Cells | set category data for chart Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace ChangeSeriesChartType
{
    // Demonstrates creating a workbook, adding sample data, inserting a column chart with two series, then converting the second series to a line chart and customizing its markers, finally saving the file as ChangedSeriesChart.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data
                // Categories (X‑axis)
                sheet.Cells["A2"].PutValue("Q1");
                sheet.Cells["A3"].PutValue("Q2");
                sheet.Cells["A4"].PutValue("Q3");
                sheet.Cells["A5"].PutValue("Q4");

                // First series – will stay as Column
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["B3"].PutValue(150);
                sheet.Cells["B4"].PutValue(180);
                sheet.Cells["B5"].PutValue(200);

                // Second series – will be changed to Line
                sheet.Cells["C2"].PutValue(80);
                sheet.Cells["C3"].PutValue(130);
                sheet.Cells["C4"].PutValue(170);
                sheet.Cells["C5"].PutValue(210);

                // Add a chart (initially Column type) that contains both series
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
                Chart chart = sheet.Charts[chartIndex];

                // Add the first series (Column)
                chart.NSeries.Add("B2:B5", true);
                // Add the second series (Column initially, will be changed)
                chart.NSeries.Add("C2:C5", true);

                // Set the category (X‑axis) data
                chart.NSeries.CategoryData = "A2:A5";

                // Change the second series to a line chart type
                Series secondSeries = chart.NSeries[1];
                secondSeries.Type = ChartType.Line;

                // Optional: customize the line series appearance
                secondSeries.Marker.MarkerStyle = ChartMarkerType.Circle;
                // Size property is not available in some versions; omitted for compatibility
                secondSeries.Marker.ForegroundColor = System.Drawing.Color.Red;
                secondSeries.Marker.BackgroundColor = System.Drawing.Color.Yellow;

                // Save the workbook
                string outputPath = "ChangedSeriesChart.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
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
